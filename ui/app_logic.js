// Office Local Studio Unified Frontend (Word + Excel + PowerPoint + Native Explorer)
(function () {
  const {
    App,
    applyDocumentTheme,
    applyHostStyleVariables,
  } = window.__McpExtApps;

  const KIND_BADGE = {
    word: "📘",
    excel: "📗",
    ppt: "📙",
    image: "🖼️",
    inspector: "📦",
  };

  const state = {
    connected: false,
    hostCaps: {},
    hasDocument: false,
    docKind: "word", // "word" | "excel" | "ppt"
    canEdit: true,
    legacyUpgradeExt: null,
    localBlobOnly: false,
    fileInfo: null,
    stats: null,

    // Word state
    outline: [],
    placeholders: [],
    uniquePlaceholders: [],
    nodes: {},
    renderedPages: 0,
    naturalPaperWidth: 794,
    zoomMode: "fit",
    paperTone: "white",
    quickEditEnabled: true,

    // Excel state
    sheetNames: [],
    activeSheet: "",
    sheetData: null,
    excelFilter: "",
    selStart: { r: 0, c: 0 },
    selEnd: { r: 0, c: 0 },
    isDraggingCells: false,

    // PPT / E-book / Visio state
    slides: [],
    activeSlideIndex: 0,
    slideHdCache: {},
    pptEditPanelOpen: false,

    // Image state
    imageBase64: "",
    imageMime: "image/png",
    exif: [],
    imgZoom: 1,
    imgRot: 0,
    imgBg: "checker", // "checker" | "dark" | "white"

    // Inspector state (Archive / Notebook / Email / Font)
    inspectorType: "",
    canExportXlsx: false,
    entries: [],
    cells: [],
    headers: {},
    attachments: [],
    bodyText: "",
    fontBase64: "",
    fontMime: "",
    archiveFilter: "",

    // Shared UI state
    recentFiles: [],
    workspaceFiles: [],
    undo: { canUndo: false, undoCount: 0, lastSummary: null },
    drawerOpen: false,
    drawerTab: "outline", // "outline" | "replace" | "files"
    searchQuery: "",
    editingTarget: null, // { mode: "word"|"ppt"|"excel", nodeId, anchorId, label, text, row, col }
    browserListing: null,
    busy: false,
  };

  const el = (id) => document.getElementById(id);

  function escapeHtml(str) {
    return String(str ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function formatBytes(bytes) {
    if (!bytes && bytes !== 0) return "";
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }

  function formatNum(n) {
    return Number(n || 0).toLocaleString("zh-CN");
  }

  function countCjkHan(str) {
    const m = String(str || "").match(/[\u4e00-\u9fff\u3400-\u4dbf\uf900-\ufaff]/g);
    return m ? m.length : 0;
  }

  function pathToFileUri(winOrPosixPath) {
    let p = String(winOrPosixPath || "").replace(/\\/g, "/");
    if (!p.startsWith("/")) p = "/" + p;
    return "file://" + encodeURI(p);
  }

  let toastTimer = null;
  function showToast(msg, kind = "info", actionLabel = null, onAction = null) {
    const t = el("ws-toast");
    t.className = `ws-toast ${kind}`;
    t.innerHTML = `<span style="flex:1;line-height:1.45">${escapeHtml(msg)}</span>`;
    if (actionLabel && typeof onAction === "function") {
      const btn = document.createElement("button");
      btn.className = "ws-btn ws-btn-primary";
      btn.style.padding = "3px 8px";
      btn.textContent = actionLabel;
      btn.onclick = () => {
        t.classList.add("hidden");
        onAction();
      };
      t.appendChild(btn);
    }
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
      t.classList.add("hidden");
    }, actionLabel ? 8000 : 4200);
  }

  function setBusy(flag) {
    state.busy = flag;
    el("ws-loading").classList.toggle("active", !!flag);
  }

  // ---------------- MCP App Bridge ----------------
  const app = new App(
    { name: "Office Local Studio", version: "2.0.0" },
    {},
    { autoResize: false }
  );

  function applyHostCtx(ctx) {
    if (!ctx) return;
    if (ctx.theme) {
      try {
        applyDocumentTheme(ctx.theme);
      } catch (_) {}
      document.documentElement.setAttribute("data-theme", ctx.theme);
    }
    if (ctx.styles && ctx.styles.variables) {
      try {
        applyHostStyleVariables(ctx.styles.variables);
      } catch (_) {}
    }
  }

  app.ontoolinput = ({ arguments: args }) => {
    setBusy(true);
    if (args && args.file_path) {
      el("ws-cur-filename").textContent = args.file_path.split(/[\\/]/).pop();
    }
  };

  app.ontoolresult = async (result) => {
    try {
      const data = result && result.structuredContent;
      if (data) {
        ingestMetadata(data);
        if (data.hasDocument && data.fileInfo && data.fileInfo.path) {
          await loadFullDocumentFromServer(data.fileInfo.path, {
            focusQuery: data.focusQuery || "",
            preserveScroll: false,
          });
        } else {
          renderEmptyView();
        }
      }
    } catch (err) {
      showToast(`加载失败：${err.message || err}`, "error");
    } finally {
      setBusy(false);
    }
  };

  app.ontoolcancelled = () => setBusy(false);
  app.onhostcontextchanged = (ctx) => applyHostCtx(ctx);

  async function callTool(name, args = {}) {
    const res = await app.callServerTool({ name, arguments: args });
    if (res && res.isError) {
      const errMsg =
        (res.structuredContent && res.structuredContent.error) ||
        (res.content && res.content[0] && res.content[0].text) ||
        `调用 ${name} 失败`;
      throw new Error(errMsg);
    }
    return res.structuredContent || {};
  }

  function base64ToUint8Array(b64) {
    const bin = atob(b64);
    const len = bin.length;
    const out = new Uint8Array(len);
    for (let i = 0; i < len; i++) {
      out[i] = bin.charCodeAt(i);
    }
    return out;
  }

  function ingestMetadata(data) {
    if (!data) return;
    if ("hasDocument" in data) state.hasDocument = !!data.hasDocument;
    if (data.docKind) state.docKind = data.docKind;
    if ("canEdit" in data) state.canEdit = !!data.canEdit;
    state.legacyUpgradeExt = data.legacyUpgradeExt || null;
    if (data.fileInfo) state.fileInfo = data.fileInfo;
    if (data.stats) state.stats = data.stats;

    // Word fields
    if (data.outline) state.outline = data.outline;
    if (data.placeholders) state.placeholders = data.placeholders;
    if (data.uniquePlaceholders) state.uniquePlaceholders = data.uniquePlaceholders;
    if (data.nodes) state.nodes = data.nodes;

    // Excel fields
    if (data.sheetNames) state.sheetNames = data.sheetNames;
    if (data.activeSheet) state.activeSheet = data.activeSheet;
    if (data.sheetData) state.sheetData = data.sheetData;

    // PPT fields
    if (data.slides) state.slides = data.slides;
    if (typeof data.initialSlideIndex === "number") {
      state.activeSlideIndex = data.initialSlideIndex;
    }
    if (data.initialSlidePngBase64) {
      state.slideHdCache[0] = data.initialSlidePngBase64;
    }
    if (typeof data.activeSlideIndex === "number" && data.activeSlidePngBase64) {
      state.activeSlideIndex = data.activeSlideIndex;
      state.slideHdCache[data.activeSlideIndex] = data.activeSlidePngBase64;
    }

    // Image & Inspector fields
    state.canExportXlsx = !!data.canExportXlsx;
    if ("imageBase64" in data) state.imageBase64 = data.imageBase64 || "";
    if (data.imageMime) state.imageMime = data.imageMime;
    if (data.exif) state.exif = data.exif;
    if (data.inspectorType) state.inspectorType = data.inspectorType;
    if (data.entries) state.entries = data.entries;
    if (data.cells) state.cells = data.cells;
    if (data.headers) state.headers = data.headers;
    if (data.attachments) state.attachments = data.attachments;
    if ("bodyText" in data) state.bodyText = data.bodyText || "";
    if ("fontBase64" in data) state.fontBase64 = data.fontBase64 || "";
    if (data.fontMime) state.fontMime = data.fontMime;

    if (data.recentFiles) state.recentFiles = data.recentFiles;
    if (data.workspaceFiles) state.workspaceFiles = data.workspaceFiles;
    if (data.undo) state.undo = data.undo;
    state.localBlobOnly = false;
    refreshChrome();
  }

  // ---------------- Unified Document Loader ----------------
  async function loadFullDocumentFromServer(filePath, opts = {}) {
    const { preserveScroll = false, focusQuery = "", flashAnchorId = null } = opts;
    const viewport = el("ws-viewport");
    const prevScrollTop = viewport.scrollTop;

    setBusy(true);
    try {
      const bundle = await callTool("app_get_doc_bundle", { file_path: filePath });
      state.slideHdCache = {};
      ingestMetadata(bundle);

      if (state.docKind === "word") {
        viewport.style.padding = "18px 14px 48px 14px";
        viewport.style.overflow = "auto";
        const firstChunk = await callTool("app_read_docx_chunk", {
          file_path: filePath,
          chunk_index: 0,
        });
        const totalChunks = firstChunk.totalChunks || 1;
        const parts = [base64ToUint8Array(firstChunk.chunkBase64)];
        for (let idx = 1; idx < totalChunks; idx++) {
          const ck = await callTool("app_read_docx_chunk", {
            file_path: filePath,
            chunk_index: idx,
          });
          parts.push(base64ToUint8Array(ck.chunkBase64));
        }
        const blob = new Blob(parts, {
          type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        });
        await renderDocxBlob(blob, { preserveScroll, prevScrollTop });
        if (flashAnchorId) {
          scrollToAnchor(flashAnchorId, "ws-flash-saved", !preserveScroll);
        } else if (focusQuery) {
          locateByQuery(focusQuery);
        }
      } else if (state.docKind === "excel") {
        viewport.style.padding = "0";
        viewport.style.overflow = "hidden";
        el("ws-canvas-host").style.zoom = "1";
        state.selStart = { r: 0, c: 0 };
        state.selEnd = { r: 0, c: 0 };
        renderExcelWorkbench();
      } else if (state.docKind === "ppt") {
        viewport.style.padding = "0";
        viewport.style.overflow = "hidden";
        el("ws-canvas-host").style.zoom = "1";
        if (!preserveScroll) {
          state.activeSlideIndex = 0;
          state.pptEditPanelOpen = false;
        }
        await selectPptSlide(state.activeSlideIndex);
      } else if (state.docKind === "image") {
        viewport.style.padding = "0";
        viewport.style.overflow = "hidden";
        el("ws-canvas-host").style.zoom = "1";
        state.imgZoom = 1;
        state.imgRot = 0;
        renderImageWorkbench();
      } else if (state.docKind === "inspector") {
        viewport.style.padding = "0";
        viewport.style.overflow = "auto";
        el("ws-canvas-host").style.zoom = "1";
        state.archiveFilter = "";
        renderInspectorWorkbench();
      }
      refreshChrome();
    } catch (err) {
      showToast(`${err.message || err}`, "error");
    } finally {
      setBusy(false);
    }
  }

  // ---------------- Native Windows Explorer Picker & Reveal ----------------
  async function handlePickNativeExplorerFile() {
    if (!state.connected) {
      showToast("请先连接宿主服务", "error");
      return;
    }
    const btn = el("ws-native-open-btn");
    const origHtml = btn.innerHTML;
    btn.disabled = true;
    btn.textContent = "📂 正在选择...";
    try {
      const initDir = state.fileInfo ? state.fileInfo.parentDir : undefined;
      const res = await callTool("app_pick_native_file", initDir ? { initial_dir: initDir } : {});
      if (!res.cancelled && res.filePath) {
        await loadFullDocumentFromServer(res.filePath);
        showToast(`已打开：${res.filePath.split(/[\\/]/).pop()}`, "success");
      }
    } catch (err) {
      showToast(`打开资源管理器失败：${err.message || err}`, "error");
    } finally {
      btn.disabled = false;
      btn.innerHTML = origHtml;
    }
  }

  async function handleRevealInExplorer() {
    if (!state.fileInfo || !state.fileInfo.path) return;
    try {
      await callTool("app_reveal_in_explorer", { file_path: state.fileInfo.path });
      showToast("已在系统资源管理器中高亮定位该文件", "info");
    } catch (err) {
      showToast(`${err.message || err}`, "error");
    }
  }

  async function handleUpgradeLegacyOffice() {
    if (!state.fileInfo || !state.legacyUpgradeExt) return;
    setBusy(true);
    try {
      const res = await callTool("app_upgrade_legacy_office", {
        file_path: state.fileInfo.path,
      });
      if (res.fileInfo && res.fileInfo.path) {
        await loadFullDocumentFromServer(res.fileInfo.path);
        showToast(`已无损升级另存为新格式：${res.fileInfo.name}，现可直接双击编辑！`, "success");
      }
    } catch (err) {
      showToast(`升级转换失败：${err.message || err}`, "error");
    } finally {
      setBusy(false);
    }
  }

  // ========================================================================
  // 1. WORD WORKBENCH RENDERER
  // ========================================================================
  async function renderDocxBlob(blob, { preserveScroll = false, prevScrollTop = 0 } = {}) {
    const host = el("ws-canvas-host");
    host.style.width = "auto";
    host.style.height = "auto";
    const stage = document.createElement("div");

    await window.docx.renderAsync(blob, stage, null, {
      inWrapper: true,
      breakPages: true,
      ignoreWidth: false,
      ignoreHeight: false,
      ignoreFonts: false,
      renderHeaders: true,
      renderFooters: true,
      renderFootnotes: true,
      renderEndnotes: true,
      ignoreLastRenderedPageBreak: false,
      useBase64URL: true,
    });

    const spans = stage.querySelectorAll('span[id^="__ws_"]');
    spans.forEach((sp) => {
      const p = sp.closest("p");
      if (p && !p.dataset.wsAnchor) p.dataset.wsAnchor = sp.id;
      const td = sp.closest("td, th");
      if (td && !td.dataset.wsAnchor) td.dataset.wsAnchor = sp.id;
    });

    const sections = stage.querySelectorAll("section.docx");
    state.renderedPages = sections.length || 1;
    if (sections.length > 0) {
      const wStyle = parseFloat(sections[0].style.width || "0");
      const rawStyle = sections[0].style.width || "";
      if (rawStyle.endsWith("pt") && wStyle > 0) {
        state.naturalPaperWidth = Math.round((wStyle * 96) / 72);
      } else if (rawStyle.endsWith("mm") && wStyle > 0) {
        state.naturalPaperWidth = Math.round((wStyle * 96) / 25.4);
      } else {
        state.naturalPaperWidth = 794;
      }
    }

    host.innerHTML = "";
    while (stage.firstChild) {
      host.appendChild(stage.firstChild);
    }

    applyZoom();
    const viewport = el("ws-viewport");
    viewport.scrollTop = preserveScroll ? prevScrollTop : 0;
  }

  // ========================================================================
  // 2. EXCEL & SPREADSHEET WORKBENCH RENDERER
  // ========================================================================
  function renderExcelWorkbench() {
    const host = el("ws-canvas-host");
    host.style.width = "100%";
    host.style.height = "100%";
    const sd = state.sheetData;
    if (!sd) {
      host.innerHTML = `<div class="ws-empty-state">无法解析工作表数据</div>`;
      return;
    }

    const colHeaders = sd.colHeaders || [];
    const colWidths = sd.colWidths || [];
    const rows = sd.rows || [];
    const mergedMap = {};
    (sd.mergedRanges || []).forEach((m) => {
      mergedMap[`${m.r}:${m.c}`] = m;
    });

    const filterQ = (state.excelFilter || "").trim().toLowerCase();

    let thead = `<thead><tr><th class="ws-corner-hdr"></th>`;
    colHeaders.forEach((ch, ci) => {
      const w = colWidths[ci] || 110;
      thead += `<th style="min-width:${w}px;width:${w}px">${escapeHtml(ch)}</th>`;
    });
    thead += `</tr></thead>`;

    let tbody = `<tbody>`;
    rows.forEach((rowCells, ri) => {
      if (filterQ && ri > 0) {
        const matchRow = rowCells.some(
          (c) => c && c.v && String(c.v).toLowerCase().includes(filterQ)
        );
        if (!matchRow) return;
      }
      tbody += `<tr><td class="ws-row-hdr">${ri + 1}</td>`;
      rowCells.forEach((cell, ci) => {
        if (cell.mergedSkip) return;
        const mg = mergedMap[`${ri}:${ci}`];
        const spanAttrs = mg
          ? `${mg.rowspan > 1 ? ` rowspan="${mg.rowspan}"` : ""}${mg.colspan > 1 ? ` colspan="${mg.colspan}"` : ""}`
          : "";
        const st = cell.s || {};
        const inlineStyles = [];
        if (st.b) inlineStyles.push("font-weight:700");
        if (st.i) inlineStyles.push("font-style:italic");
        if (st.align) inlineStyles.push(`text-align:${st.align}`);
        if (st.bg) inlineStyles.push(`background-color:${st.bg}22`);
        const cls = [
          "ws-excel-cell",
          typeof cell.num === "number" && !st.align ? "is-num" : "",
          cell.f ? "is-formula" : "",
        ]
          .filter(Boolean)
          .join(" ");

        tbody += `<td class="${cls}" data-r="${ri}" data-c="${ci}"${spanAttrs}${
          inlineStyles.length ? ` style="${inlineStyles.join(";")}"` : ""
        } title="${cell.f ? escapeHtml(`公式: ${cell.raw} → ${cell.v}`) : escapeHtml(cell.v)}">${escapeHtml(cell.v)}</td>`;
      });
      tbody += `</tr>`;
    });
    tbody += `</tbody>`;

    const sheetTabsHtml = (state.sheetNames || [])
      .map(
        (sn) =>
          `<button class="ws-sheet-tab ${sn === state.activeSheet ? "active" : ""}" data-sheet="${escapeHtml(sn)}">${escapeHtml(sn)}</button>`
      )
      .join("");

    host.innerHTML = `
      <div class="ws-excel-wrap">
        <div class="ws-excel-scroll" id="ws-excel-scroll">
          <table class="ws-excel-table" id="ws-excel-table">
            ${thead}
            ${tbody}
          </table>
        </div>
        <div class="ws-excel-footer">
          <div class="ws-sheet-tabs" id="ws-sheet-tabs">${sheetTabsHtml}</div>
          <div class="ws-sel-summary" id="ws-sel-summary"></div>
        </div>
      </div>
    `;

    // Bind cell selection, range selection, and double-click edit
    const tableEl = el("ws-excel-table");
    tableEl.addEventListener("mousedown", (e) => {
      const td = e.target.closest && e.target.closest(".ws-excel-cell");
      if (!td) return;
      const r = parseInt(td.dataset.r, 10);
      const c = parseInt(td.dataset.c, 10);
      if (e.shiftKey) {
        state.selEnd = { r, c };
      } else {
        state.selStart = { r, c };
        state.selEnd = { r, c };
        state.isDraggingCells = true;
      }
      updateExcelSelectionUI();
    });

    tableEl.addEventListener("mouseover", (e) => {
      if (!state.isDraggingCells) return;
      const td = e.target.closest && e.target.closest(".ws-excel-cell");
      if (!td) return;
      state.selEnd = {
        r: parseInt(td.dataset.r, 10),
        c: parseInt(td.dataset.c, 10),
      };
      updateExcelSelectionUI();
    });

    window.addEventListener(
      "mouseup",
      () => {
        state.isDraggingCells = false;
      },
      { once: false }
    );

    tableEl.addEventListener("dblclick", (e) => {
      const td = e.target.closest && e.target.closest(".ws-excel-cell");
      if (!td) return;
      if (!state.canEdit) {
        showToast("旧版 .xls 请点击顶栏「升级为 .xlsx」后再编辑单元格", "info");
        return;
      }
      const r = parseInt(td.dataset.r, 10);
      const c = parseInt(td.dataset.c, 10);
      const cell = state.sheetData.rows[r][c];
      const addr = `${state.sheetData.colHeaders[c]}${r + 1}`;
      openGenericEditor({
        mode: "excel",
        row: r,
        col: c,
        label: `工作表「${state.activeSheet}」单元格 ${addr}`,
        text: cell.raw ?? cell.v ?? "",
      });
    });

    host.querySelectorAll("[data-sheet]").forEach((btn) => {
      btn.onclick = () => switchExcelSheet(btn.dataset.sheet);
    });

    updateExcelSelectionUI();
  }

  function updateExcelSelectionUI() {
    if (state.docKind !== "excel" || !state.sheetData) return;
    const rMin = Math.min(state.selStart.r, state.selEnd.r);
    const rMax = Math.max(state.selStart.r, state.selEnd.r);
    const cMin = Math.min(state.selStart.c, state.selEnd.c);
    const cMax = Math.max(state.selStart.c, state.selEnd.c);

    const tableEl = el("ws-excel-table");
    if (tableEl) {
      tableEl.querySelectorAll(".ws-excel-cell").forEach((td) => {
        const r = parseInt(td.dataset.r, 10);
        const c = parseInt(td.dataset.c, 10);
        const isPrimary = r === state.selStart.r && c === state.selStart.c;
        const inRange = r >= rMin && r <= rMax && c >= cMin && c <= cMax;
        td.classList.toggle("selected", isPrimary);
        td.classList.toggle("in-range", inRange && !isPrimary);
      });
    }

    // Update Formula Bar
    const r0 = state.selStart.r;
    const c0 = state.selStart.c;
    const colHdr = (state.sheetData.colHeaders || [])[c0] || "A";
    el("ws-cell-addr").textContent = `${colHdr}${r0 + 1}`;
    const primaryCell =
      state.sheetData.rows[r0] && state.sheetData.rows[r0][c0]
        ? state.sheetData.rows[r0][c0]
        : { raw: "" };
    el("ws-fx-input").value = primaryCell.raw ?? primaryCell.v ?? "";

    // Compute Excel status-bar summary stats across selection
    let countNonEmpty = 0;
    const nums = [];
    for (let r = rMin; r <= rMax; r++) {
      const row = state.sheetData.rows[r];
      if (!row) continue;
      for (let c = cMin; c <= cMax; c++) {
        const cell = row[c];
        if (!cell || cell.mergedSkip) continue;
        if (String(cell.v ?? "").trim() !== "") countNonEmpty++;
        if (typeof cell.num === "number" && !Number.isNaN(cell.num)) {
          nums.push(cell.num);
        }
      }
    }

    const sumEl = el("ws-sel-summary");
    if (sumEl) {
      if (nums.length > 0) {
        const sum = nums.reduce((a, b) => a + b, 0);
        const avg = sum / nums.length;
        const minV = Math.min(...nums);
        const maxV = Math.max(...nums);
        const fmt = (x) =>
          Number.isInteger(x) ? x.toLocaleString("zh-CN") : Number(x.toFixed(4)).toLocaleString("zh-CN");
        sumEl.innerHTML =
          `<span>计数: <strong>${countNonEmpty}</strong></span>` +
          `<span>求和: <strong>${fmt(sum)}</strong></span>` +
          `<span>均值: <strong>${fmt(avg)}</strong></span>` +
          `<span>最小: <strong>${fmt(minV)}</strong></span>` +
          `<span>最大: <strong>${fmt(maxV)}</strong></span>`;
      } else {
        sumEl.innerHTML = `<span>选中计数: <strong>${countNonEmpty}</strong>（双击单元格或通过上方 fx 栏直接修改）</span>`;
      }
    }
  }

  async function switchExcelSheet(sheetName) {
    if (!state.fileInfo || sheetName === state.activeSheet) return;
    setBusy(true);
    try {
      const data = await callTool("app_read_excel_sheet", {
        file_path: state.fileInfo.path,
        sheet_name: sheetName,
        max_rows: 500,
      });
      ingestMetadata(data);
      state.selStart = { r: 0, c: 0 };
      state.selEnd = { r: 0, c: 0 };
      renderExcelWorkbench();
    } catch (err) {
      showToast(`切换工作表失败：${err.message}`, "error");
    } finally {
      setBusy(false);
    }
  }

  async function commitExcelCellUpdate(row, col, newValue) {
    if (!state.fileInfo || !state.canEdit) return;
    setBusy(true);
    try {
      const bundle = await callTool("app_update_excel_cells", {
        file_path: state.fileInfo.path,
        sheet_name: state.activeSheet,
        updates: [{ row, col, value: newValue }],
      });
      ingestMetadata(bundle);
      renderExcelWorkbench();
      showToast(`已保存修改（${bundle.editResult ? bundle.editResult.summary : "单元格已更新"}）`, "success");
    } catch (err) {
      showToast(`保存单元格失败：${err.message}`, "error");
    } finally {
      setBusy(false);
    }
  }

  // ========================================================================
  // 3. POWERPOINT WORKBENCH RENDERER
  // ========================================================================
  async function selectPptSlide(idx) {
    if (!state.slides || idx < 0 || idx >= state.slides.length) return;
    state.activeSlideIndex = idx;
    if (!state.slideHdCache[idx] && state.fileInfo) {
      setBusy(true);
      try {
        const res = await callTool("app_read_ppt_slide", {
          file_path: state.fileInfo.path,
          slide_index: idx,
        });
        if (res.imagePngBase64) {
          state.slideHdCache[idx] = res.imagePngBase64;
        }
      } catch (err) {
        showToast(`加载第 ${idx + 1} 页幻灯片失败：${err.message}`, "error");
      } finally {
        setBusy(false);
      }
    }
    renderPptWorkbench();
  }

  function renderPptWorkbench() {
    const host = el("ws-canvas-host");
    host.style.width = "100%";
    host.style.height = "100%";
    const slides = state.slides || [];
    if (slides.length === 0) {
      host.innerHTML = `<div class="ws-empty-state">演示文稿中未检测到幻灯片页面</div>`;
      return;
    }

    const curIdx = Math.min(state.activeSlideIndex, slides.length - 1);
    const curSlide = slides[curIdx];
    const hdData = state.slideHdCache[curIdx];
    const hdMime = hdData && hdData.startsWith("/9j/") ? "image/jpeg" : "image/png";
    const imgSrc = hdData
      ? `data:${hdMime};base64,${hdData}`
      : curSlide.thumbJpegBase64
      ? `data:image/jpeg;base64,${curSlide.thumbJpegBase64}`
      : "";

    const filmstripHtml = slides
      .map(
        (s, i) => `
      <div class="ws-thumb-card ${i === curIdx ? "active" : ""}" data-slide-idx="${i}">
        ${
          s.thumbJpegBase64
            ? `<img class="ws-thumb-img" src="data:image/jpeg;base64,${s.thumbJpegBase64}" alt="Slide ${i + 1}" />`
            : `<div style="height:72px;background:#fff;border-radius:4px"></div>`
        }
        <div class="ws-thumb-caption"><strong>${i + 1}.</strong> ${escapeHtml(s.title)}</div>
      </div>`
      )
      .join("");

    const rows = [];
    if (state.canEdit && curSlide.shapes && curSlide.shapes.length > 0) {
      curSlide.shapes.forEach((sh) => {
        (sh.paragraphs || []).forEach((pa) => {
          rows.push(`
            <div class="ws-ppt-text-row" data-ppt-node="${escapeHtml(pa.nodeId)}" data-ppt-label="${escapeHtml(`第 ${curIdx + 1} 页 · ${sh.shapeName}`)}" data-ppt-text="${escapeHtml(pa.text)}">
              <div style="min-width:0;flex:1">
                <div style="font-size:11px;color:var(--ws-accent);font-weight:600;margin-bottom:2px">${escapeHtml(sh.shapeName)}</div>
                <div style="font-size:12.5px;line-height:1.45;word-break:break-word">${escapeHtml(pa.text)}</div>
              </div>
              <span class="ws-btn" style="padding:2px 7px;font-size:11px">✏️ 快改</span>
            </div>`);
        });
      });
    }

    const editToggleBtnHtml =
      rows.length > 0
        ? `<button class="ws-btn ${state.pptEditPanelOpen ? "active" : ""}" id="ws-ppt-toggle-edit">✏️ 快改本页文字 (${rows.length})</button>`
        : "";

    let textBlocksHtml = "";
    if (state.pptEditPanelOpen && rows.length > 0) {
      textBlocksHtml = `
        <div class="ws-ppt-inspector" id="ws-ppt-inspector">
          <div style="font-weight:700;font-size:12.5px;margin-bottom:8px;display:flex;justify-content:space-between;align-items:center">
            <span>✏️ 本页文本框无损快改（点击任意条目修改并自动重绘幻灯片）</span>
            <button class="ws-btn" id="ws-ppt-close-edit" style="padding:2px 7px;font-size:11px">收起 ▲</button>
          </div>
          ${rows.join("")}
          ${
            curSlide.notes
              ? `<div style="margin-top:10px;padding-top:8px;border-top:1px solid var(--ws-border-subtle);font-size:12px;color:var(--ws-text-muted)"><strong>🎤 演讲者备注：</strong>${escapeHtml(curSlide.notes)}</div>`
              : ""
          }
        </div>`;
    } else if (curSlide.notes) {
      textBlocksHtml = `
        <div class="ws-ppt-inspector">
          <div style="font-size:12px;color:var(--ws-text-muted)"><strong>🎤 演讲者备注：</strong>${escapeHtml(curSlide.notes)}</div>
        </div>`;
    }

    host.innerHTML = `
      <div class="ws-ppt-layout">
        <div class="ws-ppt-filmstrip" id="ws-ppt-filmstrip">${filmstripHtml}</div>
        <div class="ws-ppt-main" id="ws-ppt-main">
          <div class="ws-ppt-nav">
            <button class="ws-btn" id="ws-ppt-prev" ${curIdx <= 0 ? "disabled" : ""}>◀ 上一页</button>
            <span style="font-weight:600;font-size:12.5px">第 ${curIdx + 1} / ${slides.length} 页 · ${escapeHtml(curSlide.title)}</span>
            <button class="ws-btn" id="ws-ppt-next" ${curIdx >= slides.length - 1 ? "disabled" : ""}>下一页 ▶</button>
            ${editToggleBtnHtml}
          </div>
          <div class="ws-ppt-stage-card">
            ${imgSrc ? `<img class="ws-ppt-stage-img" src="${imgSrc}" alt="Slide ${curIdx + 1}" />` : ""}
          </div>
          ${textBlocksHtml}
        </div>
      </div>
    `;

    const toggleEditBtn = el("ws-ppt-toggle-edit");
    if (toggleEditBtn) {
      toggleEditBtn.onclick = () => {
        state.pptEditPanelOpen = !state.pptEditPanelOpen;
        renderPptWorkbench();
        if (state.pptEditPanelOpen) {
          const insp = el("ws-ppt-inspector");
          if (insp) insp.scrollIntoView({ behavior: "smooth", block: "nearest" });
        }
      };
    }
    const closeEditBtn = el("ws-ppt-close-edit");
    if (closeEditBtn) {
      closeEditBtn.onclick = () => {
        state.pptEditPanelOpen = false;
        renderPptWorkbench();
      };
    }

    host.querySelectorAll("[data-slide-idx]").forEach((card) => {
      card.onclick = () => selectPptSlide(parseInt(card.dataset.slideIdx, 10));
    });
    const prevBtn = el("ws-ppt-prev");
    const nextBtn = el("ws-ppt-next");
    if (prevBtn) prevBtn.onclick = () => selectPptSlide(curIdx - 1);
    if (nextBtn) nextBtn.onclick = () => selectPptSlide(curIdx + 1);

    host.querySelectorAll("[data-ppt-node]").forEach((row) => {
      row.onclick = () => {
        openGenericEditor({
          mode: "ppt",
          nodeId: row.dataset.pptNode,
          label: row.dataset.pptLabel,
          text: row.dataset.pptText,
        });
      };
    });
  }

  // ========================================================================
  // 4. PHOTO, SCIENTIFIC IMAGE & VECTOR WORKBENCH RENDERER
  // ========================================================================
  function renderImageWorkbench() {
    const host = el("ws-canvas-host");
    host.style.width = "100%";
    host.style.height = "100%";
    const st = state.stats || {};
    const nFrames = st.frameCount || 1;
    const curFrame = st.frameIndex || 0;
    const src = state.imageBase64
      ? `data:${state.imageMime || "image/png"};base64,${state.imageBase64}`
      : "";

    const frameBarHtml =
      nFrames > 1
        ? `<button class="ws-btn" id="ws-img-prev" ${curFrame <= 0 ? "disabled" : ""}>◀</button>
           <span style="font-size:12px;font-weight:600">第 ${curFrame + 1} / ${nFrames} 页(帧)</span>
           <button class="ws-btn" id="ws-img-next" ${curFrame >= nFrames - 1 ? "disabled" : ""}>▶</button>`
        : "";

    const exifHtml =
      state.exif && state.exif.length > 0
        ? `<div class="ws-exif-bar">` +
          state.exif
            .map((e) => `<span>${escapeHtml(e.label)}: <strong>${escapeHtml(e.value)}</strong></span>`)
            .join("") +
          `</div>`
        : "";

    host.innerHTML = `
      <div class="ws-img-workbench">
        <div class="ws-img-toolbar">
          <div style="display:flex;align-items:center;gap:5px;flex-wrap:wrap">
            <button class="ws-btn" id="ws-img-zout">−</button>
            <button class="ws-btn" id="ws-img-zreset">${Math.round(state.imgZoom * 100)}%</button>
            <button class="ws-btn" id="ws-img-zin">+</button>
            <button class="ws-btn" id="ws-img-rot">↻ 旋转 90°</button>
            <button class="ws-btn" id="ws-img-bg">🏁 切换底色</button>
            ${frameBarHtml}
          </div>
          <div style="display:flex;align-items:center;gap:4px;flex-wrap:wrap">
            <span style="font-size:11.5px;color:var(--ws-text-muted)">一键转存格式：</span>
            <button class="ws-btn" data-conv-img="png">PNG</button>
            <button class="ws-btn" data-conv-img="jpg">JPG</button>
            <button class="ws-btn" data-conv-img="webp">WebP</button>
          </div>
        </div>
        <div class="ws-img-stage bg-${state.imgBg}" id="ws-img-stage">
          ${
            src
              ? `<img id="ws-img-el" class="ws-img-el" src="${src}" style="transform:scale(${state.imgZoom}) rotate(${state.imgRot}deg)" alt="Preview" />`
              : `<div style="color:var(--ws-text-muted)">无法解码图像内容</div>`
          }
        </div>
        ${exifHtml}
      </div>
    `;

    const applyImgTransform = () => {
      const im = el("ws-img-el");
      const zb = el("ws-img-zreset");
      if (im) im.style.transform = `scale(${state.imgZoom}) rotate(${state.imgRot}deg)`;
      if (zb) zb.textContent = `${Math.round(state.imgZoom * 100)}%`;
    };

    el("ws-img-zout").onclick = () => {
      state.imgZoom = Math.max(0.2, Math.round((state.imgZoom - 0.2) * 10) / 10);
      applyImgTransform();
    };
    el("ws-img-zin").onclick = () => {
      state.imgZoom = Math.min(5, Math.round((state.imgZoom + 0.25) * 100) / 100);
      applyImgTransform();
    };
    el("ws-img-zreset").onclick = () => {
      state.imgZoom = 1;
      state.imgRot = 0;
      applyImgTransform();
    };
    el("ws-img-rot").onclick = () => {
      state.imgRot = (state.imgRot + 90) % 360;
      applyImgTransform();
    };
    el("ws-img-bg").onclick = () => {
      const modes = ["checker", "dark", "white"];
      state.imgBg = modes[(modes.indexOf(state.imgBg) + 1) % modes.length];
      el("ws-img-stage").className = `ws-img-stage bg-${state.imgBg}`;
    };
    el("ws-img-stage").addEventListener(
      "wheel",
      (e) => {
        e.preventDefault();
        const delta = e.deltaY < 0 ? 0.15 : -0.15;
        state.imgZoom = Math.max(0.2, Math.min(6, Math.round((state.imgZoom + delta) * 100) / 100));
        applyImgTransform();
      },
      { passive: false }
    );

    const prevF = el("ws-img-prev");
    const nextF = el("ws-img-next");
    const stepFrame = async (targetIdx) => {
      if (!state.fileInfo) return;
      setBusy(true);
      try {
        const d = await callTool("app_read_image_frame", {
          file_path: state.fileInfo.path,
          frame_index: targetIdx,
        });
        ingestMetadata(d);
        renderImageWorkbench();
      } catch (err) {
        showToast(`切换页/帧失败：${err.message}`, "error");
      } finally {
        setBusy(false);
      }
    };
    if (prevF) prevF.onclick = () => stepFrame(curFrame - 1);
    if (nextF) nextF.onclick = () => stepFrame(curFrame + 1);

    host.querySelectorAll("[data-conv-img]").forEach((btn) => {
      btn.onclick = async () => {
        if (!state.fileInfo) return;
        const fmt = btn.dataset.convImg;
        setBusy(true);
        try {
          const res = await callTool("app_convert_image", {
            file_path: state.fileInfo.path,
            target_ext: fmt,
          });
          showToast(
            `已成功转换另存为：${res.outputName}（${formatBytes(res.sizeBytes)}）`,
            "success",
            "定位文件",
            () => callTool("app_reveal_in_explorer", { file_path: res.outputPath })
          );
        } catch (err) {
          showToast(`转换失败：${err.message}`, "error");
        } finally {
          setBusy(false);
        }
      };
    });
  }

  // ========================================================================
  // 5. STRUCTURED INSPECTOR (ARCHIVES / JUPYTER / FONTS / EMAILS)
  // ========================================================================
  function renderInspectorWorkbench() {
    const host = el("ws-canvas-host");
    host.style.width = "100%";
    host.style.height = "auto";
    const itype = state.inspectorType;
    const st = state.stats || {};

    if (itype === "archive") {
      const q = (state.archiveFilter || "").trim().toLowerCase();
      const entries = (state.entries || []).filter(
        (e) => !q || e.name.toLowerCase().includes(q)
      );
      host.innerHTML = `
        <div class="ws-inspector-wrap">
          <div class="ws-card" style="display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap">
            <div>
              <div style="font-weight:700;font-size:14px">📦 压缩包内容免解压透视（共 ${formatNum(st.entryCount)} 个文件）</div>
              <div style="font-size:12px;color:var(--ws-text-muted);margin-top:3px">
                压缩体积：${formatBytes(st.compressedSize)} → 解压后总大小：${formatBytes(st.totalUncompressed)}
              </div>
            </div>
            <div style="display:flex;gap:8px;align-items:center">
              <input id="ws-arc-filter" class="ws-input" style="width:190px" placeholder="🔍 搜索包内文件名..." value="${escapeHtml(state.archiveFilter)}" />
              <button class="ws-btn ws-btn-primary" id="ws-arc-extract-btn">📂 一键解压到同名文件夹</button>
            </div>
          </div>
          <div class="ws-card" style="padding:0;overflow:hidden">
            <table class="ws-stat-table" style="width:100%">
              <thead>
                <tr style="background:var(--ws-bg-elevated)">
                  <th style="text-align:left;padding:8px 12px">包内文件路径</th>
                  <th style="text-align:right;padding:8px 12px;width:110px">原始大小</th>
                  <th style="text-align:right;padding:8px 12px;width:140px">修改时间</th>
                </tr>
              </thead>
              <tbody>
                ${entries
                  .map(
                    (e) => `
                  <tr>
                    <td style="padding:7px 12px;word-break:break-all;text-align:left;font-weight:400">${escapeHtml(e.name)}</td>
                    <td style="padding:7px 12px;text-align:right">${formatBytes(e.sizeBytes)}</td>
                    <td style="padding:7px 12px;text-align:right;color:var(--ws-text-muted);font-weight:400">${escapeHtml(e.modifiedAt)}</td>
                  </tr>`
                  )
                  .join("")}
              </tbody>
            </table>
          </div>
        </div>
      `;
      const fIn = el("ws-arc-filter");
      if (fIn) {
        fIn.oninput = (ev) => {
          state.archiveFilter = ev.target.value;
          renderInspectorWorkbench();
          const nf = el("ws-arc-filter");
          if (nf) {
            nf.focus();
            nf.setSelectionRange(nf.value.length, nf.value.length);
          }
        };
      }
      const exBtn = el("ws-arc-extract-btn");
      if (exBtn) {
        exBtn.onclick = async () => {
          if (!state.fileInfo) return;
          setBusy(true);
          try {
            const res = await callTool("app_extract_archive", {
              file_path: state.fileInfo.path,
            });
            showToast(
              `已安全解压至：${res.outputDir}`,
              "success",
              "打开解压文件夹",
              () => callTool("app_reveal_in_explorer", { file_path: res.outputDir })
            );
          } catch (err) {
            showToast(`解压失败：${err.message}`, "error");
          } finally {
            setBusy(false);
          }
        };
      }
      return;
    }

    if (itype === "notebook") {
      const cellsHtml = (state.cells || [])
        .map((c, i) => {
          if (c.cellType === "markdown") {
            return `<div class="ws-card"><div style="font-size:11px;color:var(--ws-text-faint);margin-bottom:4px">Markdown</div><div style="white-space:pre-wrap;line-height:1.65">${escapeHtml(c.source)}</div></div>`;
          }
          const outs = (c.outputs || [])
            .map((o) =>
              o.kind === "image/png"
                ? `<div style="margin-top:8px"><img src="data:image/png;base64,${o.value}" style="max-width:100%;border-radius:6px;background:#fff" /></div>`
                : `<div class="ws-nb-out">${escapeHtml(o.value)}</div>`
            )
            .join("");
          return `
            <div class="ws-card">
              <div style="font-size:11px;font-weight:700;color:var(--ws-accent);margin-bottom:5px">In [${c.executionCount ?? i + 1}]:</div>
              <pre class="ws-nb-code">${escapeHtml(c.source)}</pre>
              ${outs}
            </div>`;
        })
        .join("");
      host.innerHTML = `<div class="ws-inspector-wrap">${cellsHtml}</div>`;
      return;
    }

    if (itype === "font") {
      let styleTag = document.getElementById("ws-dyn-font-style");
      if (!styleTag) {
        styleTag = document.createElement("style");
        styleTag.id = "ws-dyn-font-style";
        document.head.appendChild(styleTag);
      }
      if (state.fontBase64) {
        styleTag.textContent = `@font-face { font-family: 'WsDynamicFont'; src: url('data:${state.fontMime};base64,${state.fontBase64}'); }`;
      }
      const sample = "天地玄黄，宇宙洪荒。人工智能与数字时代的组织管理 ABCDEFGHIJKLMN abcdefghijklmn 0123456789";
      host.innerHTML = `
        <div class="ws-inspector-wrap">
          <div class="ws-card">
            <div style="font-size:15px;font-weight:700">${escapeHtml(st.family)} — ${escapeHtml(st.subfamily)}</div>
            <div style="font-size:12px;color:var(--ws-text-muted);margin-top:4px">版本：${escapeHtml(st.version || "-")} · 包含字形数：${formatNum(st.glyphCount)}</div>
            <input id="ws-font-try" class="ws-input" style="margin-top:10px" value="${escapeHtml(sample)}" placeholder="输入任意文字实时预览字体效果..." />
          </div>
          <div class="ws-card" id="ws-font-waterfall" style="font-family:'WsDynamicFont', sans-serif">
            ${[14, 18, 24, 32, 44]
              .map(
                (sz) => `
              <div style="margin-bottom:14px;border-bottom:1px solid var(--ws-border-subtle);padding-bottom:10px">
                <div style="font-size:11px;color:var(--ws-text-faint);font-family:var(--ws-font);margin-bottom:4px">${sz}px</div>
                <div class="ws-font-line" style="font-size:${sz}px;line-height:1.45;word-break:break-word">${escapeHtml(sample)}</div>
              </div>`
              )
              .join("")}
          </div>
        </div>
      `;
      const tryIn = el("ws-font-try");
      if (tryIn) {
        tryIn.oninput = (e) => {
          const val = e.target.value || sample;
          host.querySelectorAll(".ws-font-line").forEach((ln) => {
            ln.textContent = val;
          });
        };
      }
      return;
    }

    // Email / ICS / VCF
    const hdr = state.headers || {};
    const atts = state.attachments || [];
    host.innerHTML = `
      <div class="ws-inspector-wrap">
        <div class="ws-card">
          <div style="font-size:16px;font-weight:700;margin-bottom:8px">✉️ ${escapeHtml(hdr.subject)}</div>
          <div style="font-size:12px;color:var(--ws-text-muted);line-height:1.7">
            <div><strong>发件/来源：</strong>${escapeHtml(hdr.from)}</div>
            ${hdr.to ? `<div><strong>收件人：</strong>${escapeHtml(hdr.to)}</div>` : ""}
            <div><strong>日期时间：</strong>${escapeHtml(hdr.date)}</div>
            ${
              atts.length > 0
                ? `<div style="margin-top:6px"><strong>附件 (${atts.length})：</strong>${atts
                    .map((a) => `<span class="ws-chip">${escapeHtml(a)}</span>`)
                    .join(" ")}</div>`
                : ""
            }
          </div>
        </div>
        <div class="ws-card" style="white-space:pre-wrap;line-height:1.65;font-size:13px">${escapeHtml(state.bodyText)}</div>
      </div>
    `;
  }

  // ---------------- Empty Welcome View ----------------
  function renderEmptyView() {
    state.renderedPages = 0;
    const viewport = el("ws-viewport");
    viewport.style.padding = "18px 14px 48px 14px";
    viewport.style.overflow = "auto";
    const host = el("ws-canvas-host");
    host.style.zoom = "1";

    const wsFiles = state.workspaceFiles || [];
    let listHtml = "";
    if (wsFiles.length > 0) {
      listHtml =
        `<div style="text-align:left;margin-top:16px">` +
        `<div style="font-size:12px;font-weight:600;margin-bottom:6px;color:var(--ws-text-muted)">发现工作区办公文档（点击直接打开）：</div>` +
        wsFiles
          .slice(0, 8)
          .map(
            (f) => `
          <div class="ws-file-row" data-open-path="${escapeHtml(f.path)}" style="border:1px solid var(--ws-border-subtle);margin-bottom:5px">
            <div class="ws-file-row-main">
              <div class="ws-file-row-title">${KIND_BADGE[f.docKind] || "📄"} ${escapeHtml(f.name)}</div>
              <div class="ws-file-row-sub">${escapeHtml(f.parentDir)} · ${formatBytes(f.sizeBytes)}</div>
            </div>
            <span class="ws-btn ws-btn-primary" style="padding:3px 8px">打开</span>
          </div>`
          )
          .join("") +
        `</div>`;
    }

    host.innerHTML = `
      <div class="ws-empty-state" style="max-width:560px">
        <div style="font-size:32px">📘 📗 📙 🖼️ 📦</div>
        <div class="ws-empty-title">全能本地文件预览与快改工作台</div>
        <div class="ws-empty-desc">
          一站式支持本机默认不兼容的所有常用格式：<br/>
          <strong>Word / Excel / PPT / WPS / Visio</strong> · <strong>苹果 HEIC / 多页 TIFF / PSD / EMF 照片图像</strong><br/>
          <strong>Stata (.dta) / SPSS (.sav) / Parquet / SQLite / MAT 科研数据</strong> · <strong>EPUB 电子书 / 7z 压缩包 / 字体</strong>
        </div>
        <div style="display:flex;justify-content:center;gap:8px;flex-wrap:wrap">
          <button class="ws-btn ws-btn-primary" id="ws-empty-explorer-btn" style="padding:7px 14px;font-size:13px">📂 打开本机资源管理器选文件</button>
          <button class="ws-btn" id="ws-empty-drawer-btn" style="padding:7px 12px">📑 浏览工作区文件</button>
        </div>
        ${listHtml}
      </div>
    `;
    const expBtn = el("ws-empty-explorer-btn");
    if (expBtn) expBtn.onclick = handlePickNativeExplorerFile;
    const drwBtn = el("ws-empty-drawer-btn");
    if (drwBtn) drwBtn.onclick = () => openDrawer("files");
    host.querySelectorAll("[data-open-path]").forEach((row) => {
      row.onclick = () => loadFullDocumentFromServer(row.dataset.openPath);
    });
    refreshChrome();
  }

  // ---------------- Zoom (Word Mode) ----------------
  function computeScale() {
    if (state.zoomMode === "fit") {
      const vp = el("ws-viewport");
      const avail = Math.max(280, (vp ? vp.clientWidth : 600) - 32);
      const ratio = avail / (state.naturalPaperWidth || 794);
      return Math.max(0.42, Math.min(1.25, Math.round(ratio * 100) / 100));
    }
    return Number(state.zoomMode) || 1;
  }

  function applyZoom() {
    if (state.docKind !== "word") return;
    const host = el("ws-canvas-host");
    if (!host) return;
    const scale = computeScale();
    host.style.zoom = String(scale);
    const sel = el("ws-zoom-select");
    if (sel) {
      if (state.zoomMode === "fit") {
        sel.options[0].textContent = `适应宽度 (${Math.round(scale * 100)}%)`;
        sel.value = "fit";
      } else {
        sel.options[0].textContent = "适应宽度";
        sel.value = String(state.zoomMode);
      }
    }
  }

  // ---------------- Chrome & Toolbar Refresh ----------------
  function refreshChrome() {
    const hasDoc = state.hasDocument && (state.fileInfo || state.localBlobOnly);
    const isWord = state.docKind === "word";
    const isExcel = state.docKind === "excel";
    const isPpt = state.docKind === "ppt";

    el("ws-cur-kind-icon").textContent = hasDoc ? KIND_BADGE[state.docKind] || "📄" : "📄";
    el("ws-cur-filename").textContent = state.fileInfo
      ? state.fileInfo.name
      : "切换工作区文档";
    el("ws-file-btn").title = state.fileInfo
      ? `当前文档：${state.fileInfo.path}\n点击切换工作区或最近打开文档`
      : "点击切换工作区或最近打开文档";

    const canServerAct = hasDoc && !state.localBlobOnly && state.connected;
    el("ws-reveal-btn").disabled = !canServerAct;
    el("ws-reload-btn").disabled = !canServerAct;
    el("ws-export-pdf-btn").disabled = !canServerAct;
    el("ws-undo-btn").disabled = !(canServerAct && state.undo && state.undo.canUndo);
    el("ws-undo-btn").textContent =
      state.undo && state.undo.undoCount > 0
        ? `↩ 撤销 (${state.undo.undoCount})`
        : "↩ 撤销";

    // Legacy format upgrade OR scientific dataset -> .xlsx export button
    const upgBtn = el("ws-upgrade-btn");
    if (canServerAct && state.legacyUpgradeExt) {
      upgBtn.style.display = "inline-flex";
      upgBtn.textContent = `✨ 升级为 ${state.legacyUpgradeExt} 编辑`;
      upgBtn.onclick = handleUpgradeLegacyOffice;
    } else if (canServerAct && state.canExportXlsx) {
      upgBtn.style.display = "inline-flex";
      upgBtn.textContent = `📥 导出为 .xlsx 表格`;
      upgBtn.onclick = async () => {
        setBusy(true);
        try {
          const res = await callTool("app_export_data_xlsx", {
            file_path: state.fileInfo.path,
            sheet_name: state.activeSheet,
          });
          showToast(
            `已导出为 Excel 表格：${res.outputName}`,
            "success",
            "直接打开该 .xlsx",
            () => loadFullDocumentFromServer(res.outputPath)
          );
        } catch (err) {
          showToast(`导出失败：${err.message}`, "error");
        } finally {
          setBusy(false);
        }
      };
    } else {
      upgBtn.style.display = "none";
    }

    // Hide PDF export on inspector files (archives/fonts/notebooks) where PDF isn't applicable
    el("ws-export-pdf-btn").style.display =
      state.docKind === "inspector" ? "none" : "inline-flex";

    // Word-specific toolbar buttons
    el("ws-outline-btn").style.display = isWord ? "inline-flex" : "none";
    el("ws-ph-btn").style.display = isWord ? "inline-flex" : "none";
    el("ws-quickedit-toggle").style.display = isWord ? "inline-flex" : "none";
    el("ws-word-zoom-group").style.display = isWord ? "inline-flex" : "none";

    // Excel Formula Bar visibility
    el("ws-fx-bar").classList.toggle("hidden", !(hasDoc && isExcel));
    el("ws-fx-input").disabled = !state.canEdit;
    el("ws-fx-apply-btn").disabled = !state.canEdit;

    if (isWord) {
      const olCount = (state.outline || []).length;
      el("ws-outline-btn").textContent = olCount > 0 ? `📑 大纲 (${olCount})` : "📑 大纲";
      const phCount = state.stats ? state.stats.placeholderCount : 0;
      const phBtn = el("ws-ph-btn");
      phBtn.textContent = phCount > 0 ? `🏷 待填 (${phCount})` : "🔍 查找替换";
      phBtn.className =
        "ws-btn " +
        (phCount > 0 ? "ws-btn-amber" : "") +
        (state.drawerOpen && state.drawerTab === "replace" ? " active" : "");
      document.body.classList.toggle("ws-quickedit-enabled", !!state.quickEditEnabled);
      el("ws-quickedit-toggle").classList.toggle("active", !!state.quickEditEnabled);
    }

    // Attach context button
    const attachBtn = el("ws-attach-ctx-btn");
    const canAttach = !!(
      state.connected &&
      state.hostCaps &&
      state.hostCaps.updateModelContext &&
      hasDoc
    );
    attachBtn.style.display = canAttach ? "inline-flex" : "none";

    // Subbar HUD summary
    const hud = el("ws-stats-pill");
    if (!hasDoc || !state.stats) {
      hud.innerHTML = `<span>📊 支持 Word / Excel / PPT 全格式本地预览与无损快改</span>`;
    } else if (isWord) {
      const s = state.stats;
      const pagesLabel =
        state.renderedPages > 0
          ? `<span>共 <strong>${state.renderedPages}</strong> 页</span><span class="ws-sep">|</span>`
          : "";
      hud.innerHTML =
        `${pagesLabel}` +
        `<span>纯汉字 <strong>${formatNum(s.cjkHanTotal)}</strong></span>` +
        `<span class="ws-sep">|</span>` +
        `<span>MS Word 字数 <strong>${formatNum(s.msWordTotal)}</strong></span>` +
        `<span style="color:var(--ws-text-faint);font-size:11px">▾</span>`;
    } else if (isExcel) {
      const s = state.stats;
      hud.innerHTML =
        `<span>工作表 <strong>${s.sheetCount}</strong> 个</span><span class="ws-sep">|</span>` +
        `<span>规模 <strong>${formatNum(s.totalRows)} × ${s.totalCols}</strong></span><span class="ws-sep">|</span>` +
        `<span>非空 <strong>${formatNum(s.nonEmptyCells)}</strong> · 公式 <strong>${formatNum(s.formulaCells)}</strong></span>`;
    } else if (isPpt) {
      const s = state.stats;
      hud.innerHTML =
        `<span>共 <strong>${s.slideCount}</strong> 页</span><span class="ws-sep">|</span>` +
        `<span>支持键盘 ← / → 键快速翻页</span>`;
    } else if (state.docKind === "image") {
      const s = state.stats;
      hud.innerHTML =
        `<span>格式 <strong>${escapeHtml(s.format)}</strong></span><span class="ws-sep">|</span>` +
        `<span>分辨率 <strong>${s.width} × ${s.height} px</strong> (${escapeHtml(s.mode)})</span><span class="ws-sep">|</span>` +
        `<span>支持滚轮无级缩放与一键转 PNG/JPG/WebP/PDF</span>`;
    } else if (state.docKind === "inspector") {
      hud.innerHTML = `<span>📦 文件大小 <strong>${formatBytes(state.fileInfo.sizeBytes)}</strong> · 修改于 ${escapeHtml(state.fileInfo.modifiedAt)}</span>`;
    }

    if (state.drawerOpen) {
      renderDrawerContent();
    }
  }

  // ---------------- Side Drawer ----------------
  function openDrawer(tab) {
    if (state.drawerOpen && state.drawerTab === tab) {
      state.drawerOpen = false;
    } else {
      state.drawerOpen = true;
      state.drawerTab = tab;
    }
    el("ws-drawer").classList.toggle("hidden", !state.drawerOpen);
    if (state.drawerOpen) {
      renderDrawerContent();
      if (state.drawerTab === "files" && state.connected && !state.browserListing) {
        browseDir(state.fileInfo ? state.fileInfo.parentDir : undefined);
      }
    }
    refreshChrome();
    setTimeout(applyZoom, 50);
  }

  async function browseDir(dirPath) {
    if (!state.connected) return;
    try {
      const listing = await callTool("app_browse_files", dirPath ? { dir_path: dirPath } : {});
      state.browserListing = listing;
      if (state.drawerOpen && state.drawerTab === "files") {
        renderDrawerContent();
      }
    } catch (err) {
      showToast(`读取目录失败：${err.message}`, "error");
    }
  }

  function renderDrawerContent() {
    const body = el("ws-drawer-body");
    const titleEl = el("ws-drawer-title");
    document.querySelectorAll(".ws-tab-btn").forEach((b) => {
      b.classList.toggle("active", b.dataset.tab === state.drawerTab);
    });

    if (state.drawerTab === "outline") {
      titleEl.textContent = "章节大纲与全文检索";
      if (state.docKind !== "word") {
        body.innerHTML = `<div style="padding:14px;color:var(--ws-text-muted)">大纲视图适用于 Word 文档。当前文档可在「文档库」中切换其他文件。</div>`;
        return;
      }
      const q = (state.searchQuery || "").trim().toLowerCase();
      let html = `
        <div style="margin-bottom:8px">
          <input id="ws-outline-search" class="ws-input" placeholder="🔍 搜索章节或正文/表格关键词..." value="${escapeHtml(state.searchQuery)}" />
        </div>
      `;
      if (q) {
        const hits = Object.values(state.nodes || {})
          .filter((n) => n.text && n.text.toLowerCase().includes(q))
          .slice(0, 60);
        html += `<div style="font-size:11px;color:var(--ws-text-faint);margin-bottom:6px">匹配结果（${hits.length} 处）：</div>`;
        html += hits
          .map(
            (h) => `
          <div class="ws-ph-card" style="cursor:pointer" data-jump-anchor="${escapeHtml(h.anchorId)}">
            <div style="display:flex;justify-content:space-between;margin-bottom:3px">
              <span style="font-size:11px;font-weight:600;color:var(--ws-accent)">${escapeHtml(h.label)}</span>
              <button class="ws-btn" style="padding:1px 6px;font-size:11px" data-edit-anchor="${escapeHtml(h.anchorId)}">编辑</button>
            </div>
            <div style="font-size:12px;line-height:1.4">${escapeHtml(h.text.slice(0, 88))}${h.text.length > 88 ? "…" : ""}</div>
          </div>`
          )
          .join("");
      } else if (!state.outline || state.outline.length === 0) {
        html += `<div style="color:var(--ws-text-muted);padding:18px 8px;text-align:center">未检测到标题大纲，可在上方搜索任意正文或表格文字。</div>`;
      } else {
        html += state.outline
          .map(
            (item) => `
          <div class="ws-outline-item ws-outline-lvl-${Math.min(3, item.level || 1)}" data-jump-anchor="${escapeHtml(item.anchorId)}">
            <span style="opacity:0.55">§</span>
            <span style="flex:1">${escapeHtml(item.text)}</span>
          </div>`
          )
          .join("");
      }
      body.innerHTML = html;
      const sInput = el("ws-outline-search");
      if (sInput) {
        sInput.oninput = (e) => {
          state.searchQuery = e.target.value;
          renderDrawerContent();
          const inp = el("ws-outline-search");
          if (inp) {
            inp.focus();
            inp.setSelectionRange(inp.value.length, inp.value.length);
          }
        };
      }
      bindWordJumpHandlers(body);
      return;
    }

    if (state.drawerTab === "replace") {
      titleEl.textContent = "待填快改与全文无损替换";
      if (state.docKind !== "word" || !state.canEdit) {
        body.innerHTML = `<div style="padding:14px;color:var(--ws-text-muted)">批量占位符替换适用于可编辑的 .docx 文档。</div>`;
        return;
      }
      const uniques = state.uniquePlaceholders || [];
      let html = "";
      if (uniques.length > 0) {
        html += `
          <div style="margin-bottom:12px">
            <div style="font-size:12px;font-weight:700;margin-bottom:6px">🏷 自动识别待填占位项 (${uniques.length} 类)</div>
            ${uniques
              .map(
                (u) => `
              <div class="ws-ph-card">
                <div class="ws-ph-head">
                  <span class="ws-ph-token" data-jump-anchor="${escapeHtml(u.firstAnchorId)}">${escapeHtml(u.token)}</span>
                  <span class="ws-ph-loc">×${u.count} · ${escapeHtml(u.firstLocation)}</span>
                </div>
                <input class="ws-input ws-ph-fill-input" data-token="${escapeHtml(u.token)}" placeholder="输入替换内容..." />
              </div>`
              )
              .join("")}
            <button class="ws-btn ws-btn-primary" id="ws-apply-ph-btn" style="width:100%;padding:7px">✨ 一键无损填入并保存</button>
          </div>
          <hr style="border:none;border-top:1px solid var(--ws-border-subtle);margin:12px 0" />
        `;
      } else {
        html += `<div style="padding:8px 10px;border-radius:7px;background:var(--ws-green-soft);color:var(--ws-green);font-size:12px;margin-bottom:12px">✓ 当前文档无【待填】占位项</div>`;
      }
      html += `
        <div>
          <div style="font-size:12px;font-weight:700;margin-bottom:6px">🔍 全文无损查找与替换</div>
          <div style="margin-bottom:6px"><input id="ws-find-input" class="ws-input" placeholder="查找原文内容..." /></div>
          <div style="margin-bottom:8px"><input id="ws-replace-input" class="ws-input" placeholder="替换为新内容..." /></div>
          <button class="ws-btn ws-btn-primary" id="ws-run-replace-btn" style="width:100%;padding:6px">执行全文无损替换</button>
        </div>
      `;
      body.innerHTML = html;
      bindWordJumpHandlers(body);
      const applyPhBtn = el("ws-apply-ph-btn");
      if (applyPhBtn) {
        applyPhBtn.onclick = async () => {
          const reps = [];
          body.querySelectorAll(".ws-ph-fill-input").forEach((inp) => {
            if (inp.value !== "") {
              reps.push({ find: inp.dataset.token, replace: inp.value, match_all: true });
            }
          });
          if (!reps.length) return showToast("请先输入至少一项替换内容", "info");
          await runWordBatchReplace(reps);
        };
      }
      const runRepBtn = el("ws-run-replace-btn");
      if (runRepBtn) {
        runRepBtn.onclick = async () => {
          const f = el("ws-find-input").value;
          const r = el("ws-replace-input").value;
          if (!f) return showToast("请输入要查找的内容", "info");
          await runWordBatchReplace([{ find: f, replace: r, match_all: true }]);
        };
      }
      return;
    }

    if (state.drawerTab === "files") {
      titleEl.textContent = "打开与切换 Office 文档";
      const curPath = state.fileInfo ? state.fileInfo.path : "";
      const wsFiles = state.workspaceFiles || [];
      const recents = state.recentFiles || [];
      const listing = state.browserListing;

      let html = `
        <button class="ws-btn ws-btn-primary" id="ws-drawer-explorer-btn" style="width:100%;padding:8px;margin-bottom:10px;font-size:12.5px">
          📂 调起 Windows 资源管理器选文件...
        </button>
      `;

      if (wsFiles.length > 0) {
        html += `<div style="font-size:11.5px;font-weight:700;color:var(--ws-text-muted);margin:6px 0 4px">工作区办公文档 (${wsFiles.length})</div>`;
        html += wsFiles
          .slice(0, 12)
          .map(
            (f) => `
          <div class="ws-file-row ${f.path === curPath ? "current" : ""}" data-open-file="${escapeHtml(f.path)}">
            <div class="ws-file-row-main">
              <div class="ws-file-row-title" title="${escapeHtml(f.name)}">${KIND_BADGE[f.docKind] || "📄"} ${escapeHtml(f.name)}</div>
              <div class="ws-file-row-sub">${escapeHtml(f.modifiedAt)} · ${formatBytes(f.sizeBytes)}</div>
            </div>
          </div>`
          )
          .join("");
      }

      if (recents.length > 0) {
        html += `<div style="font-size:11.5px;font-weight:700;color:var(--ws-text-muted);margin:10px 0 4px">最近打开</div>`;
        html += recents
          .slice(0, 8)
          .map(
            (f) => `
          <div class="ws-file-row ${f.path === curPath ? "current" : ""}" data-open-file="${escapeHtml(f.path)}">
            <div class="ws-file-row-main">
              <div class="ws-file-row-title" title="${escapeHtml(f.name)}">${KIND_BADGE[f.docKind] || "🕘"} ${escapeHtml(f.name)}</div>
              <div class="ws-file-row-sub">${escapeHtml(f.parentDir)}</div>
            </div>
          </div>`
          )
          .join("");
      }

      if (listing) {
        const filesArr = listing.officeFiles || listing.docxFiles || [];
        html += `<hr style="border:none;border-top:1px solid var(--ws-border-subtle);margin:10px 0" />`;
        html += `<div style="font-size:11.5px;font-weight:700;color:var(--ws-text-muted);margin-bottom:5px">快捷目录跳转</div>`;
        html += `<div class="ws-chip-bar">`;
        (listing.shortcuts || []).forEach((sc) => {
          html += `<span class="ws-chip" data-browse-dir="${escapeHtml(sc.path)}">${escapeHtml(sc.label)}</span>`;
        });
        (listing.drives || []).forEach((drv) => {
          html += `<span class="ws-chip" data-browse-dir="${escapeHtml(drv)}">${escapeHtml(drv)}</span>`;
        });
        html += `</div>`;
        html += `<div style="font-size:11px;color:var(--ws-text-muted);word-break:break-all;margin-bottom:6px;padding:4px 6px;background:var(--ws-bg-elevated);border-radius:4px">📂 ${escapeHtml(listing.currentDir)}</div>`;
        if (listing.parentDir) {
          html += `<div class="ws-file-row" data-browse-dir="${escapeHtml(listing.parentDir)}"><div class="ws-file-row-title">⬆️ 返回上级目录</div></div>`;
        }
        filesArr.forEach((f) => {
          html += `
            <div class="ws-file-row ${f.path === curPath ? "current" : ""}" data-open-file="${escapeHtml(f.path)}">
              <div class="ws-file-row-main">
                <div class="ws-file-row-title">${KIND_BADGE[f.docKind] || "📄"} ${escapeHtml(f.name)}</div>
                <div class="ws-file-row-sub">${escapeHtml(f.modifiedAt)} · ${formatBytes(f.sizeBytes)}</div>
              </div>
            </div>`;
        });
        (listing.directories || []).slice(0, 60).forEach((d) => {
          html += `
            <div class="ws-file-row" data-browse-dir="${escapeHtml(d.path)}">
              <div class="ws-file-row-main"><div class="ws-file-row-title">📁 ${escapeHtml(d.name)}</div></div>
            </div>`;
        });
      }

      body.innerHTML = html;
      const expBtn = el("ws-drawer-explorer-btn");
      if (expBtn) expBtn.onclick = handlePickNativeExplorerFile;
      body.querySelectorAll("[data-open-file]").forEach((row) => {
        row.onclick = () => {
          state.drawerOpen = false;
          el("ws-drawer").classList.add("hidden");
          loadFullDocumentFromServer(row.dataset.openFile);
        };
      });
      body.querySelectorAll("[data-browse-dir]").forEach((row) => {
        row.onclick = () => browseDir(row.dataset.browseDir);
      });
    }
  }

  function bindWordJumpHandlers(container) {
    container.querySelectorAll("[data-jump-anchor]").forEach((item) => {
      item.onclick = (e) => {
        if (e.target && e.target.dataset && e.target.dataset.editAnchor) return;
        scrollToAnchor(item.dataset.jumpAnchor, "ws-flash-locate", true);
        if (window.innerWidth < 700) {
          state.drawerOpen = false;
          el("ws-drawer").classList.add("hidden");
          refreshChrome();
        }
      };
    });
    container.querySelectorAll("[data-edit-anchor]").forEach((btn) => {
      btn.onclick = (e) => {
        e.stopPropagation();
        openWordNodeEditor(btn.dataset.editAnchor);
      };
    });
  }

  function scrollToAnchor(anchorId, flashClass = "ws-flash-locate", doScroll = true) {
    const host = el("ws-canvas-host");
    const targetSpan = document.getElementById(anchorId);
    const targetEl =
      (targetSpan && (targetSpan.closest("p") || targetSpan.closest("td"))) ||
      host.querySelector(`[data-ws-anchor="${anchorId}"]`);
    if (!targetEl) return false;
    if (doScroll) targetEl.scrollIntoView({ behavior: "smooth", block: "center" });
    targetEl.classList.remove("ws-flash-locate", "ws-flash-saved");
    void targetEl.offsetWidth;
    targetEl.classList.add(flashClass);
    setTimeout(() => targetEl.classList.remove(flashClass), 2200);
    return true;
  }

  function locateByQuery(query) {
    if (!query || state.docKind !== "word") return;
    const q = query.trim().toLowerCase();
    const hitOutline = (state.outline || []).find((o) => o.text.toLowerCase().includes(q));
    if (hitOutline) return scrollToAnchor(hitOutline.anchorId, "ws-flash-locate", true);
    const hitNode = Object.values(state.nodes || {}).find(
      (n) => n.text && n.text.toLowerCase().includes(q)
    );
    if (hitNode) scrollToAnchor(hitNode.anchorId, "ws-flash-locate", true);
  }

  // ---------------- Unified Lossless Modal Editor (Word / Excel / PPT) ----------------
  function openWordNodeEditor(anchorId) {
    if (!state.canEdit) {
      showToast("旧版 .doc 文档请先点击顶栏「升级为 .docx」后再直接双击修改", "info");
      return;
    }
    const node = state.nodes && state.nodes[anchorId];
    if (!node) {
      showToast("该区域为页眉/页脚或装饰元素，请在「查找替换」中修改", "info");
      return;
    }
    openGenericEditor({
      mode: "word",
      nodeId: node.nodeId,
      anchorId,
      label: `${node.label} (${node.nodeId})`,
      text: node.text || "",
    });
  }

  function openGenericEditor(target) {
    state.editingTarget = target;
    el("ws-edit-loc-badge").textContent = target.label;
    const ta = el("ws-edit-textarea");
    ta.rows = target.mode === "excel" ? 4 : 7;
    ta.value = target.text || "";
    updateEditCounter();

    const aiBtn = el("ws-edit-ask-ai-btn");
    aiBtn.style.display =
      state.connected && state.hostCaps && state.hostCaps.message
        ? "inline-flex"
        : "none";

    el("ws-edit-backdrop").classList.remove("hidden");
    setTimeout(() => ta.focus(), 20);
  }

  function updateEditCounter() {
    const tgt = state.editingTarget;
    if (!tgt) return;
    const orig = tgt.text || "";
    const cur = el("ws-edit-textarea").value;
    if (tgt.mode === "excel") {
      el("ws-edit-counter").textContent = `输入数值、文本或以 = 开头的 Excel 公式（100% 保留工作簿原有格式与图表）`;
      return;
    }
    const origHan = countCjkHan(orig);
    const curHan = countCjkHan(cur);
    const diff = curHan - origHan;
    const diffStr = diff === 0 ? "字数不变" : diff > 0 ? `+${diff} 汉字` : `${diff} 汉字`;
    el("ws-edit-counter").textContent = `当前 ${curHan} 汉字 / ${cur.length} 字符（${diffStr}）· 保存时 100% 保留原排版样式`;
  }

  async function saveGenericEdit() {
    const tgt = state.editingTarget;
    if (!tgt || !state.fileInfo) return;
    const newText = el("ws-edit-textarea").value;
    if (newText === tgt.text) {
      el("ws-edit-backdrop").classList.add("hidden");
      return;
    }

    const saveBtn = el("ws-edit-save-btn");
    saveBtn.disabled = true;
    saveBtn.textContent = "正在无损写回...";
    try {
      if (tgt.mode === "word") {
        const bundle = await callTool("app_update_node", {
          file_path: state.fileInfo.path,
          node_id: tgt.nodeId,
          new_text: newText,
        });
        el("ws-edit-backdrop").classList.add("hidden");
        ingestMetadata(bundle);
        await loadFullDocumentFromServer(state.fileInfo.path, {
          preserveScroll: true,
          flashAnchorId: tgt.anchorId,
        });
        showToast(`已无损保存至 Word 原文档`, "success");
      } else if (tgt.mode === "excel") {
        el("ws-edit-backdrop").classList.add("hidden");
        await commitExcelCellUpdate(tgt.row, tgt.col, newText);
      } else if (tgt.mode === "ppt") {
        const curSlide = state.activeSlideIndex;
        const bundle = await callTool("app_update_ppt_node", {
          file_path: state.fileInfo.path,
          node_id: tgt.nodeId,
          new_text: newText,
          active_slide: curSlide,
        });
        el("ws-edit-backdrop").classList.add("hidden");
        state.slideHdCache = {};
        ingestMetadata(bundle);
        renderPptWorkbench();
        showToast("已无损保存至 PPT 并刷新当前幻灯片高清预览", "success");
      }
    } catch (err) {
      showToast(`保存失败：${err.message || err}`, "error");
    } finally {
      saveBtn.disabled = false;
      saveBtn.textContent = "💾 保存并写回原文件 (Ctrl+Enter)";
    }
  }

  async function runWordBatchReplace(replacements) {
    if (!state.fileInfo) return;
    setBusy(true);
    try {
      const bundle = await callTool("app_batch_replace", {
        file_path: state.fileInfo.path,
        replacements,
      });
      const editRes = bundle.editResult || {};
      ingestMetadata(bundle);
      if (editRes.changed) {
        await loadFullDocumentFromServer(state.fileInfo.path, { preserveScroll: true });
        showToast(`无损替换完成：更新 ${editRes.replacedCount} 处`, "success");
      } else {
        showToast("未找到匹配内容", "info");
      }
    } catch (err) {
      showToast(`替换失败：${err.message}`, "error");
    } finally {
      setBusy(false);
    }
  }

  async function handleUndo() {
    if (!state.fileInfo || !state.undo || !state.undo.canUndo) return;
    setBusy(true);
    try {
      const prevSlide = state.activeSlideIndex;
      const bundle = await callTool("app_undo_edit", {
        file_path: state.fileInfo.path,
      });
      const restored =
        (bundle.undoResult && bundle.undoResult.restoredSummary) || "上次修改";
      await loadFullDocumentFromServer(state.fileInfo.path, { preserveScroll: true });
      if (state.docKind === "ppt" && prevSlide > 0) {
        await selectPptSlide(prevSlide);
      }
      showToast(`已撤销：${restored}`, "success");
    } catch (err) {
      showToast(`撤销失败：${err.message}`, "error");
    } finally {
      setBusy(false);
    }
  }

  // ---------------- Export PDF ----------------
  async function handleExportPdf() {
    if (!state.fileInfo) return;
    const btn = el("ws-export-pdf-btn");
    const origLabel = btn.innerHTML;
    btn.disabled = true;
    btn.textContent = "⏳ 正在导出...";
    setBusy(true);
    try {
      const res = await callTool("app_export_pdf", {
        file_path: state.fileInfo.path,
      });
      const pagesInfo = res.pageCount ? `共 ${res.pageCount} 页 · ` : "";
      showToast(
        `PDF 导出成功：${res.pdfName}（${pagesInfo}${formatBytes(res.sizeBytes)}）`,
        "success",
        "在侧边栏打开 PDF",
        () => tryOpenFileInAuxPane(res.pdfPath)
      );
    } catch (err) {
      showToast(`${err.message || err}`, "error");
    } finally {
      btn.disabled = false;
      btn.innerHTML = origLabel;
      setBusy(false);
    }
  }

  async function tryOpenFileInAuxPane(filePath) {
    try {
      const uri = pathToFileUri(filePath);
      const res = await app.request(
        {
          method: "com.google.antigravity/toggle-aux-pane",
          params: { tabType: "fileView", uri },
        },
        {
          "~standard": {
            version: 1,
            vendor: "office-studio",
            validate: (v) => ({ value: v }),
          },
        }
      );
      if (res && res.isError) {
        await callTool("app_reveal_in_explorer", { file_path: filePath });
      }
    } catch (_) {
      await callTool("app_reveal_in_explorer", { file_path: filePath });
    }
  }

  // ---------------- Stats Modal ----------------
  function openStatsModal() {
    if (!state.stats || !state.fileInfo) return;
    if (state.docKind !== "word") {
      showToast(`当前文件：${state.fileInfo.path}`, "info");
      return;
    }
    const s = state.stats;
    const fi = state.fileInfo;
    const margins = (fi.pageSetup && fi.pageSetup.marginsCm) || {};
    const marginStr =
      margins.top !== undefined
        ? `上 ${margins.top}cm / 下 ${margins.bottom}cm / 左 ${margins.left}cm / 右 ${margins.right}cm`
        : "标准页边距";

    el("ws-stats-modal-body").innerHTML = `
      <div class="ws-stat-grid">
        <div class="ws-stat-box">
          <div class="ws-stat-label">纯汉字数（含表格）</div>
          <div class="ws-stat-val">${formatNum(s.cjkHanTotal)}</div>
          <div class="ws-stat-sub">仅正文：${formatNum(s.cjkHanBody)} · 表格内：${formatNum(s.cjkHanTables)}</div>
        </div>
        <div class="ws-stat-box">
          <div class="ws-stat-label">MS Word 字数（含标点/西文词/含表）</div>
          <div class="ws-stat-val">${formatNum(s.msWordTotal)}</div>
          <div class="ws-stat-sub">仅正文（不含表）：${formatNum(s.msWordBody)}</div>
        </div>
        <div class="ws-stat-box">
          <div class="ws-stat-label">中文字符 + 中文标点</div>
          <div class="ws-stat-val">${formatNum(s.cjkWithPunctTotal)}</div>
          <div class="ws-stat-sub">对应 Word「中文字符和朝鲜语单词」</div>
        </div>
        <div class="ws-stat-box">
          <div class="ws-stat-label">字符数（不计空格）</div>
          <div class="ws-stat-val">${formatNum(s.charsNoSpaces)}</div>
          <div class="ws-stat-sub">计空格总字符：${formatNum(s.charsWithSpaces)}</div>
        </div>
      </div>
      <table class="ws-stat-table">
        <tr><td>仿真 A4 渲染页数</td><td>${state.renderedPages || "-"} 页</td></tr>
        <tr><td>西文单词与数字串数</td><td>${formatNum(s.enWordsTotal)}</td></tr>
        <tr><td>非空正文段落数</td><td>${formatNum(s.paragraphCount)} 段</td></tr>
        <tr><td>表格数量 / 内嵌插图数量</td><td>${s.tableCount} 张表 / ${s.imageCount} 幅图</td></tr>
        <tr><td>待填占位项数量</td><td>${s.placeholderCount} 处</td></tr>
        <tr><td>纸张规格与页边距</td><td>${fi.pageSetup ? `${fi.pageSetup.widthMm}×${fi.pageSetup.heightMm}mm` : "A4"}（${marginStr}）</td></tr>
      </table>
    `;
    el("ws-stats-backdrop").classList.remove("hidden");
  }

  async function attachDocContextToChat() {
    if (!state.fileInfo || !state.stats) return;
    try {
      const ctxText = `[Office 预览器当前打开文档]\n- 类型: ${state.docKind.toUpperCase()}\n- 路径: ${state.fileInfo.path}`;
      await app.updateModelContext({ content: [{ type: "text", text: ctxText }] });
      showToast("已将当前文档路径挂载到您的下一条对话消息", "success");
    } catch (err) {
      showToast(`挂载失败：${err.message}`, "error");
    }
  }

  async function askAiToPolishCurrentTarget() {
    const tgt = state.editingTarget;
    if (!tgt || !state.fileInfo) return;
    try {
      const prompt =
        `请帮我优化当前文档（\`${state.fileInfo.path}\`）中 **${tgt.label}** 的以下内容，并使用 \`edit_docx_text\` 无损写回：\n\n` +
        `> ${el("ws-edit-textarea").value}`;
      el("ws-edit-backdrop").classList.add("hidden");
      await app.sendMessage({ role: "user", content: [{ type: "text", text: prompt }] });
      showToast("已发送至对话区交由智能体处理", "success");
    } catch (err) {
      showToast(`发送失败：${err.message}`, "error");
    }
  }

  // ---------------- Event Wiring ----------------
  function bindEvents() {
    el("ws-native-open-btn").onclick = handlePickNativeExplorerFile;
    el("ws-file-btn").onclick = () => openDrawer("files");
    el("ws-reveal-btn").onclick = handleRevealInExplorer;
    el("ws-upgrade-btn").onclick = handleUpgradeLegacyOffice;
    el("ws-outline-btn").onclick = () => openDrawer("outline");
    el("ws-ph-btn").onclick = () => openDrawer("replace");
    el("ws-drawer-close").onclick = () => {
      state.drawerOpen = false;
      el("ws-drawer").classList.add("hidden");
      refreshChrome();
      setTimeout(applyZoom, 50);
    };

    document.querySelectorAll(".ws-tab-btn").forEach((btn) => {
      btn.onclick = () => {
        state.drawerTab = btn.dataset.tab;
        renderDrawerContent();
        if (state.drawerTab === "files" && state.connected && !state.browserListing) {
          browseDir(state.fileInfo ? state.fileInfo.parentDir : undefined);
        }
        refreshChrome();
      };
    });

    el("ws-reload-btn").onclick = () => {
      if (state.fileInfo && state.fileInfo.path) {
        loadFullDocumentFromServer(state.fileInfo.path, { preserveScroll: true });
        showToast("已从磁盘重新读取最新文件", "info");
      }
    };

    el("ws-undo-btn").onclick = handleUndo;
    el("ws-export-pdf-btn").onclick = handleExportPdf;
    el("ws-stats-pill").onclick = openStatsModal;
    el("ws-attach-ctx-btn").onclick = attachDocContextToChat;

    el("ws-quickedit-toggle").onclick = () => {
      state.quickEditEnabled = !state.quickEditEnabled;
      refreshChrome();
    };

    // Excel formula bar & row filter events
    el("ws-fx-apply-btn").onclick = () => {
      commitExcelCellUpdate(
        state.selStart.r,
        state.selStart.c,
        el("ws-fx-input").value
      );
    };
    el("ws-fx-input").addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        commitExcelCellUpdate(
          state.selStart.r,
          state.selStart.c,
          el("ws-fx-input").value
        );
      }
    });
    el("ws-excel-filter-input").oninput = (e) => {
      state.excelFilter = e.target.value;
      renderExcelWorkbench();
    };

    // Word zoom & paper tone
    el("ws-zoom-select").onchange = (e) => {
      const v = e.target.value;
      state.zoomMode = v === "fit" ? "fit" : parseFloat(v);
      applyZoom();
    };
    el("ws-zoom-out").onclick = () => {
      state.zoomMode = Math.max(0.5, Math.round((computeScale() - 0.1) * 10) / 10);
      applyZoom();
    };
    el("ws-zoom-in").onclick = () => {
      state.zoomMode = Math.min(1.75, Math.round((computeScale() + 0.1) * 10) / 10);
      applyZoom();
    };
    el("ws-paper-btn").onclick = () => {
      const order = ["white", "warm", "night"];
      const labels = { white: "📄 白纸", warm: "📜 暖纸", night: "🌙 夜读" };
      const next = order[(order.indexOf(state.paperTone) + 1) % order.length];
      state.paperTone = next;
      document.body.setAttribute("data-paper", next);
      el("ws-paper-btn").textContent = labels[next];
    };

    // Word double-click quick edit
    el("ws-canvas-host").addEventListener("dblclick", (e) => {
      if (state.docKind !== "word" || !state.quickEditEnabled) return;
      const p = e.target.closest && e.target.closest("p[data-ws-anchor]");
      const td = e.target.closest && e.target.closest("td[data-ws-anchor], th[data-ws-anchor]");
      const target = p || td;
      if (target && target.dataset.wsAnchor) {
        e.preventDefault();
        openWordNodeEditor(target.dataset.wsAnchor);
      }
    });

    // PPT ArrowLeft / ArrowRight keyboard navigation
    window.addEventListener("keydown", (e) => {
      if (state.docKind !== "ppt") return;
      const activeTag = document.activeElement && document.activeElement.tagName;
      if (activeTag === "INPUT" || activeTag === "TEXTAREA") return;
      if (!el("ws-edit-backdrop").classList.contains("hidden")) return;
      if (e.key === "ArrowLeft" || e.key === "PageUp") {
        e.preventDefault();
        selectPptSlide(state.activeSlideIndex - 1);
      } else if (e.key === "ArrowRight" || e.key === "PageDown") {
        e.preventDefault();
        selectPptSlide(state.activeSlideIndex + 1);
      }
    });

    // Modal Editor events
    el("ws-edit-textarea").oninput = updateEditCounter;
    el("ws-edit-textarea").addEventListener("keydown", (e) => {
      if ((e.ctrlKey || e.metaKey) && e.key === "Enter") {
        e.preventDefault();
        saveGenericEdit();
      } else if (e.key === "Escape") {
        el("ws-edit-backdrop").classList.add("hidden");
      }
    });
    el("ws-edit-save-btn").onclick = saveGenericEdit;
    el("ws-edit-cancel-btn").onclick = () => el("ws-edit-backdrop").classList.add("hidden");
    el("ws-edit-close-btn").onclick = () => el("ws-edit-backdrop").classList.add("hidden");
    el("ws-edit-ask-ai-btn").onclick = askAiToPolishCurrentTarget;

    el("ws-stats-close-btn").onclick = () => el("ws-stats-backdrop").classList.add("hidden");
    el("ws-stats-backdrop").onclick = (e) => {
      if (e.target === el("ws-stats-backdrop")) el("ws-stats-backdrop").classList.add("hidden");
    };

    if (window.ResizeObserver) {
      const ro = new ResizeObserver(() => {
        if (state.docKind === "word" && state.zoomMode === "fit" && state.renderedPages > 0) {
          applyZoom();
        }
      });
      ro.observe(el("ws-viewport"));
    }
  }

  async function boot() {
    bindEvents();
    renderEmptyView();
    if (window.parent === window) return;

    try {
      await app.connect();
      state.connected = true;
      state.hostCaps = app.getHostCapabilities() || {};
      applyHostCtx(app.getHostContext());
      refreshChrome();
    } catch (err) {
      showToast(`连接宿主通信桥失败：${err.message || err}`, "error");
    }
  }

  boot();
})();
