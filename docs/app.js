(() => {
  "use strict";

  const {
    columnName,
    parseAddress,
    splitSheetAddress,
    formulaSheetName,
    rowsToTsv,
    buildGroups,
    groupStartsCollapsed,
    coveredByCollapsed,
    manualHiddenFlags,
    viewHiddenRows,
  } = window.SheetLogic;

  const ROW_HEIGHT = 34;
  const COL_WIDTH = 150;
  const MIN_COL_WIDTH = 26;
  const MAX_COL_WIDTH = 2000;
  const MIN_ROW_HEIGHT = 22;
  const MAX_ROW_HEIGHT = 800;
  const ROW_LABEL_WIDTH = 62;
  // The pages of the web version lie in folders below the scripts.
  const BASE = document.documentElement.dataset.site || "./";
  const MAX_SPILL = 2000;
  const MAX_ROWS = 100000;
  const MAX_TEXT_ROWS = 1000000;
  const MAX_COLS = 1024;
  const COL_OVERSCAN = 2;
  // Chromium stops laying out an element near 33.5 million device pixels, so
  // this stays safe on a screen scaled to 300%.
  const MAX_SCROLL_HEIGHT = 8000000;
  const TEXT_EXTENSIONS = ["csv", "tsv", "txt"];
  // Statistics over more cells than this wait until the selection settles.
  const IMMEDIATE_STAT_CELLS = 200000;
  const MAX_FILE_BYTES = 30 * 1024 * 1024;
  // Clipboard data is built synchronously, so very large ranges can freeze the view.
  const MAX_COPY_CELLS = 500000;
  const MAX_FROZEN_ROWS = 80;
  const MAX_FROZEN_COLS = 40;
  const ZOOMS = [0.5, 0.75, 0.9, 1, 1.1, 1.25, 1.5, 2];
  const ACCEPTED = new Set([
    "csv",
    "tsv",
    "txt",
    "xlsx",
    "xls",
    "xlsm",
    "xlsb",
    "ods",
    "cell",
  ]);
  const $ = (id) => document.getElementById(id);
  const elements = {
    fileInput: $("fileInput"),
    empty: $("emptyState"),
    viewer: $("viewer"),
    gridViewport: $("gridViewport"),
    gridInner: $("gridInner"),
    tabs: $("sheetTabs"),
    search: $("searchInput"),
    searchCount: $("searchCount"),
    toast: $("toast"),
    dragOverlay: $("dragOverlay"),
    sheetNotice: $("sheetNotice"),
    sheetObjects: $("sheetObjects"),
    sheetObjectsSummary: $("sheetObjectsSummary"),
    sheetObjectList: $("sheetObjectList"),
    updateCheck: $("updateCheckButton"),
    updateBanner: $("updateBanner"),
    updateMessage: $("updateMessage"),
    updateInstall: $("updateInstallButton"),
  };
  const state = {
    workbook: null,
    file: null,
    activeIndex: 0,
    sheet: null,
    rowCount: 30,
    colCount: 12,
    actualRows: 0,
    actualCols: 0,
    cellKeys: [],
    valueCellCount: 0,
    filledCellCount: 0,
    rowHeight: ROW_HEIGHT,
    rowHeights: [],
    rowOffsets: [],
    columnWidths: [],
    columnOffsets: [],
    compactGrid: false,
    selected: { r: 0, c: 0 },
    selectionAnchor: { r: 0, c: 0 },
    selectionScope: "cells",
    matches: [],
    matchIndex: -1,
    query: "",
    renderPending: false,
    objectsBySheet: [],
    objectUrls: [],
    stylesBySheet: [],
    rowStylesBySheet: [],
    columnStylesBySheet: [],
    richTextBySheet: [],
    conditionalRulesBySheet: [],
    tableLooksBySheet: [],
    sparklinesBySheet: [],
    conditionalFormats: null,
    defaultCellStyle: {},
    statCells: [],
    freeze: { rows: 0, cols: 0, rowStart: 0, colStart: 0, topRow: 0, topCol: 0 },
    freezeBySheet: [],
    baseRowHeights: [],
    baseColumnWidths: [],
    naturalRowHeights: [],
    naturalColumnWidths: [],
    rowHidden: [],
    colHidden: [],
    rowLevels: [],
    colLevels: [],
    rowGroups: [],
    colGroups: [],
    rowGroupCollapsed: [],
    colGroupCollapsed: [],
    rowManualHidden: [],
    colManualHidden: [],
    rowConcealed: [],
    colConcealed: [],
    outlineInfo: [],
    outlineBySheet: [],
    filterSpansBySheet: [],
    filterSpans: [],
    threadsBySheet: [],
    threads: new Map(),
    pivotsBySheet: [],
    pivots: [],
    revealHiddenBySheet: [],
    showFormulasBySheet: [],
    zoom: 1,
    searchIndex: [],
    calculate: false,
    calc: null,
    extension: "",
    viewQuery: "",
    viewHiddenRows: [],
    searchTruncated: false,
    searchMatchCase: false,
    searchWholeCell: false,
    searchThisSheet: false,
    sheetVisibility: [],
    validationsBySheet: [],
    measureToken: 0,
    openToken: 0,
    rowRenderKey: 0,
    layoutVersion: 0,
    textOptions: {},
  };
  const tauriInvoke = window.__TAURI__?.core?.invoke;
  let toastTimer = 0;
  let searchGeneration = 0;
  let dragDepth = 0;
  let notePinned = false;
  let wheelZoom = 0;
  let selectionDragging = false;
  let headerSelectionDrag = null;
  let resizeSession = null;

  function showToast(message, isError = false, duration = 5000) {
    clearTimeout(toastTimer);
    elements.toast.textContent = message;
    elements.toast.classList.toggle("error", isError);
    elements.toast.classList.remove("hidden");
    toastTimer = setTimeout(
      () => elements.toast.classList.add("hidden"),
      duration,
    );
  }

  function extension(name) {
    return name.split(".").pop().toLowerCase();
  }

  function t(key, values) {
    return window.SheetviewI18n.t(key, values);
  }

  function countLabel(count, kind) {
    const formatted = count.toLocaleString(window.SheetviewI18n.locale());
    return t(`count.${kind}.${count === 1 ? "one" : "many"}`, { n: formatted });
  }

  function selectionBounds() {
    return {
      firstRow: Math.min(state.selectionAnchor.r, state.selected.r),
      lastRow: Math.max(state.selectionAnchor.r, state.selected.r),
      firstCol: Math.min(state.selectionAnchor.c, state.selected.c),
      lastCol: Math.max(state.selectionAnchor.c, state.selected.c),
    };
  }

  function dataRowCount() {
    return Math.max(1, Math.min(state.rowCount, state.actualRows));
  }

  function dataColCount() {
    return Math.max(1, Math.min(state.colCount, state.actualCols));
  }

  function inSelection(r, c, bounds = selectionBounds()) {
    return r >= bounds.firstRow && r <= bounds.lastRow &&
      c >= bounds.firstCol && c <= bounds.lastCol;
  }

  function rebuildColumnOffsets() {
    state.columnOffsets = [ROW_LABEL_WIDTH];
    for (const width of state.columnWidths)
      state.columnOffsets.push(state.columnOffsets.at(-1) + width);
  }

  function gridWidth() {
    return state.columnOffsets.at(-1);
  }

  function initializeRowOffsets() {
    state.rowHeights = Array(state.rowCount).fill(state.rowHeight);
    state.rowOffsets = [state.rowHeight];
    for (const height of state.rowHeights)
      state.rowOffsets.push(state.rowOffsets.at(-1) + height);
  }

  function gridHeight() {
    return state.rowOffsets.at(-1);
  }

  let scrollScale = window.GridMetrics.scrollScale(0, 0, MAX_SCROLL_HEIGHT);
  let scrollShift = 0;
  let lastScrollTop = 0;

  // Row offsets count content pixels. The scroll area can be shorter than the
  // content, and scrollShift is the distance between the two at this position.
  function contentTop() {
    return elements.gridViewport.scrollTop + scrollShift;
  }

  function updateScrollScale() {
    scrollScale = window.GridMetrics.scrollScale(
      gridHeight(), elements.gridViewport.clientHeight, MAX_SCROLL_HEIGHT);
    elements.gridInner.style.height = `${scrollScale.height}px`;
  }

  function setContentTop(y) {
    const viewport = elements.gridViewport;
    const next = Math.max(0, Math.min(gridHeight() - viewport.clientHeight, y));
    viewport.scrollTop = scrollScale.toScroll(next);
    lastScrollTop = viewport.scrollTop;
    scrollShift = scrollScale.scaled ? next - lastScrollTop : 0;
  }

  // Wheel and key scrolling move the content pixel for pixel. A longer jump,
  // such as dragging the scrollbar, moves in proportion to the whole sheet.
  function followScroll() {
    if (!scrollScale.scaled) {
      scrollShift = 0;
      return;
    }
    const viewport = elements.gridViewport;
    const top = viewport.scrollTop;
    const moved = top - lastScrollTop;
    if (!moved) return;
    lastScrollTop = top;
    const near = viewport.clientHeight * 2;
    if (Math.abs(moved) > near) {
      scrollShift = scrollScale.toContent(top) - top;
      return;
    }
    const target = top + scrollShift;
    const nearEnd = top < near || top > scrollScale.height - viewport.clientHeight - near;
    if (nearEnd && Math.abs(scrollScale.toScroll(target) - top) > 1) setContentTop(target);
  }

  function rowAtOffset(y) {
    return window.GridMetrics.indexAtOffset(state.rowOffsets, state.rowCount, y);
  }

  function columnAtContentX(x) {
    return window.GridMetrics.indexAtOffset(state.columnOffsets, state.colCount, x);
  }

  // Frozen columns stay mounted. The other columns are only mounted near the viewport.
  function columnWindow() {
    const viewport = elements.gridViewport;
    return window.GridMetrics.columnWindow({
      scrollLeft: viewport.scrollLeft,
      viewWidth: viewport.clientWidth || 1200,
      count: state.colCount,
      freezeStart: state.freeze.colStart,
      freezeCount: state.freeze.cols,
      overscan: COL_OVERSCAN,
      offsets: state.columnOffsets,
    });
  }

  function appendVisibleColumns(parent, build) {
    const window = columnWindow();
    const frozenEdge = state.freeze.cols ? window.frozenEnd - 1 : -1;
    for (let c = state.freeze.colStart; c < window.frozenEnd; c++) {
      if (state.columnWidths[c] === 0) continue;
      parent.append(build(c, true, c === frozenEdge));
    }
    const gap = state.columnOffsets[window.first] - state.columnOffsets[window.frozenEnd];
    if (gap > 0) {
      const spacer = document.createElement("div");
      spacer.className = "grid-spacer";
      spacer.style.width = `${gap}px`;
      parent.append(spacer);
    }
    for (let c = window.first; c < window.last; c++) {
      if (state.columnWidths[c] === 0) continue;
      parent.append(build(c, false, false));
    }
    return window;
  }

  function emptyFreeze() {
    return { rows: 0, cols: 0, rowStart: 0, colStart: 0, topRow: 0, topCol: 0 };
  }

  function zoomSize(size) {
    if (!size) return 0;
    return Math.max(1, Math.round(size * state.zoom));
  }

  function unzoomSize(displayed, min, max) {
    const base = Math.round(displayed / state.zoom);
    return Math.max(min, Math.min(max, base));
  }

  function headerHeight() {
    return zoomSize(state.rowHeight);
  }

  function scaledFontSize(value) {
    const size = parseFloat(value);
    if (!Number.isFinite(size)) return value;
    const unit = /pt\s*$/i.test(String(value)) ? "pt" : "px";
    return `${Math.round(size * state.zoom * 10) / 10}${unit}`;
  }

  function isFrozenRow(r) {
    return r >= state.freeze.rowStart && r < state.freeze.rowStart + state.freeze.rows;
  }

  function isFrozenCol(c) {
    return c >= state.freeze.colStart && c < state.freeze.colStart + state.freeze.cols;
  }

  function revealHidden() {
    return Boolean(state.revealHiddenBySheet[state.activeIndex]);
  }

  function hiddenCounts() {
    let rows = 0;
    let cols = 0;
    for (const hidden of state.rowHidden) if (hidden) rows++;
    for (const hidden of state.colHidden) if (hidden) cols++;
    return { rows, cols };
  }

  function concealedCounts() {
    let rows = 0;
    let cols = 0;
    for (const hidden of state.rowConcealed) if (hidden) rows++;
    for (const hidden of state.colConcealed) if (hidden) cols++;
    return { rows, cols };
  }

  function applyOutlineFlags() {
    const rowCovered = coveredByCollapsed(
      state.rowCount, state.rowGroups, state.rowGroupCollapsed);
    const colCovered = coveredByCollapsed(
      state.colCount, state.colGroups, state.colGroupCollapsed);
    state.rowConcealed = state.rowManualHidden.map((hidden, index) =>
      hidden || rowCovered[index]);
    state.colConcealed = state.colManualHidden.map((hidden, index) =>
      hidden || colCovered[index]);
  }

  function rememberOutline() {
    state.outlineBySheet[state.activeIndex] = {
      rows: state.rowGroupCollapsed.slice(),
      cols: state.colGroupCollapsed.slice(),
    };
  }

  function refreshOutlineLayout() {
    applyOutlineFlags();
    applyHiddenBases();
    applyFreezeLayout(state.freeze);
    renderGridStructure();
    renderRows();
    updateOutlineControls();
    updateHiddenButton();
    updateDimensionText();
    scrollCellIntoView(state.selected.r, state.selected.c);
    elements.gridViewport.focus({ preventScroll: true });
  }

  function toggleGroup(axis, index) {
    const collapsed = axis === "row" ? state.rowGroupCollapsed : state.colGroupCollapsed;
    collapsed[index] = !collapsed[index];
    rememberOutline();
    refreshOutlineLayout();
  }

  function setOutlineLevel(level) {
    state.rowGroupCollapsed = state.rowGroups.map((group) => group.level >= level);
    state.colGroupCollapsed = state.colGroups.map((group) => group.level >= level);
    rememberOutline();
    refreshOutlineLayout();
  }

  function outlineDepth() {
    let depth = 0;
    for (const group of state.rowGroups) depth = Math.max(depth, group.level);
    for (const group of state.colGroups) depth = Math.max(depth, group.level);
    return depth;
  }

  function outlineMatchesLevel(level) {
    const groups = [
      ...state.rowGroups.map((group, index) => [group, state.rowGroupCollapsed[index]]),
      ...state.colGroups.map((group, index) => [group, state.colGroupCollapsed[index]]),
    ];
    return groups.length > 0 && groups.every(([group, collapsed]) =>
      Boolean(collapsed) === (group.level >= level));
  }

  function updateOutlineControls() {
    const host = $("outlineLevels");
    if (!host) return;
    const depth = outlineDepth();
    host.replaceChildren();
    host.classList.toggle("hidden", depth === 0);
    if (!depth) return;
    for (let level = 1; level <= depth + 1; level++) {
      const button = document.createElement("button");
      button.type = "button";
      button.className = "outline-level";
      button.textContent = String(level);
      const expandsAll = level === depth + 1;
      button.title = expandsAll
        ? t("outline.showAll")
        : t("outline.hide", { level });
      button.setAttribute("aria-label", expandsAll
        ? t("outline.showAllShort")
        : t("outline.hideShort", { level }));
      button.setAttribute("aria-pressed", String(outlineMatchesLevel(level)));
      button.addEventListener("click", () => setOutlineLevel(level));
      host.append(button);
    }
  }

  function appendOutlineToggle(parent, axis, index) {
    const groups = axis === "row" ? state.rowGroups : state.colGroups;
    const collapsed = axis === "row" ? state.rowGroupCollapsed : state.colGroupCollapsed;
    const groupIndex = groups.findIndex((group) => group.summary === index);
    if (groupIndex < 0) return;
    const closed = Boolean(collapsed[groupIndex]);
    const button = document.createElement("button");
    button.type = "button";
    button.className = "outline-toggle";
    button.textContent = closed ? "+" : "−";
    button.title = closed ? t("outline.expand") : t("outline.collapse");
    button.setAttribute("aria-label", closed ? t("outline.expandShort") : t("outline.collapseShort"));
    button.addEventListener("pointerdown", (event) => {
      if (event.button !== 0) return;
      event.preventDefault();
      event.stopPropagation();
      toggleGroup(axis, groupIndex);
    });
    parent.append(button);
  }

  function applyHiddenBases() {
    const show = revealHidden();
    state.baseRowHeights = state.naturalRowHeights.map((height, r) => {
      if (state.viewHiddenRows[r]) return 0;
      return !show && state.rowConcealed[r] ? 0 : height;
    });
    state.baseColumnWidths = state.naturalColumnWidths.map((width, c) =>
      !show && state.colConcealed[c] ? 0 : width);
  }

  // A mark on the visible row or column that borders a concealed one.
  function concealmentMarks(index, flags) {
    if (revealHidden() || !flags) return [];
    const marks = [];
    if (index > 0 && flags[index - 1]) marks.push("hides-before");
    if (flags[index + 1]) marks.push("hides-after");
    return marks;
  }

  function rowInActiveFilter(r) {
    return state.filterSpans.some((span) => r >= span.r1 && r <= span.r2);
  }

  function concealmentMessage(r, c) {
    if (state.rowHeights[r] !== 0 && state.columnWidths[c] !== 0) return "";
    if (state.viewHiddenRows[r]) return t("hidden.view");
    if (!revealHidden() && state.rowHidden[r] && rowInActiveFilter(r)) return t("hidden.filter");
    if (!revealHidden() && (state.rowManualHidden[r] || state.colManualHidden[c])) return t("hidden.file");
    if (!revealHidden() && (state.rowConcealed[r] || state.colConcealed[c])) return t("hidden.group");
    return t("hidden.freeze");
  }

  function frozenRowHeight() {
    let height = 0;
    for (let i = 0; i < state.freeze.rows; i++)
      height += state.rowHeights[state.freeze.rowStart + i] || 0;
    return height;
  }

  function frozenColWidth() {
    let width = 0;
    for (let i = 0; i < state.freeze.cols; i++)
      width += state.columnWidths[state.freeze.colStart + i] || 0;
    return width;
  }

  function normalizeFreeze(pane) {
    if (!pane) return emptyFreeze();
    let rows = Math.max(0, Math.round(Number(pane.rows) || 0));
    let cols = Math.max(0, Math.round(Number(pane.cols) || 0));
    if (!rows && !cols) return emptyFreeze();
    let topRow = rows ? Math.max(rows, Math.round(Number(pane.topRow ?? pane.rows) || rows)) : 0;
    let topCol = cols ? Math.max(cols, Math.round(Number(pane.topCol ?? pane.cols) || cols)) : 0;
    topRow = Math.min(state.rowCount, Math.max(0, topRow));
    topCol = Math.min(state.colCount, Math.max(0, topCol));
    rows = Math.min(rows, topRow, MAX_FROZEN_ROWS);
    cols = Math.min(cols, topCol, MAX_FROZEN_COLS);
    if (!rows && !cols) return emptyFreeze();
    const rowStart = rows ? topRow - rows : 0;
    const colStart = cols ? topCol - cols : 0;
    if (rowStart < 0 || colStart < 0) return emptyFreeze();
    return {
      rows,
      cols,
      rowStart,
      colStart,
      topRow: rowStart + rows,
      topCol: colStart + cols,
    };
  }

  function applyFreezeLayout(pane) {
    state.layoutVersion++;
    state.freeze = normalizeFreeze(pane);
    // Base sizes stay at 100%. Zoom and hidden rows above a scrolled freeze
    // are applied only to the sizes used for layout.
    state.rowHeights = state.baseRowHeights.map((height, r) =>
      r < state.freeze.rowStart ? 0 : zoomSize(height));
    state.columnWidths = state.baseColumnWidths.map((width, c) =>
      c < state.freeze.colStart ? 0 : zoomSize(width));
    state.rowOffsets = [headerHeight()];
    for (const height of state.rowHeights)
      state.rowOffsets.push(state.rowOffsets.at(-1) + height);
    rebuildColumnOffsets();
  }

  function firstVisibleIndex(sizes) {
    const index = sizes.findIndex((size) => size > 0);
    return index < 0 ? 0 : index;
  }

  function moveIndex(index, delta, limit, hidden) {
    if (!delta) return index;
    let next = index + delta;
    while (next >= 0 && next < limit && hidden(next)) next += delta;
    if (next < 0 || next >= limit || hidden(next)) return index;
    return next;
  }

  function positionFreezeStrip() {
    const strip = elements.gridInner.querySelector(".freeze-strip");
    if (!strip || !state.freeze.rows) return;
    // Move the strip with scrollTop instead of a transform so sticky columns
    // inside it still stick to the viewport.
    strip.style.top = `${elements.gridViewport.scrollTop + state.rowOffsets[0]}px`;
  }

  function positionFrozenMerges() {
    const dx = elements.gridViewport.scrollLeft;
    for (const merge of elements.gridInner.querySelectorAll(".grid-merge.frozen-col"))
      merge.style.left = `${Number(merge.dataset.left) + dx}px`;
  }

  function layoutFreezeStrip() {
    const strip = elements.gridInner.querySelector(".freeze-strip");
    if (!strip) return;
    let offset = 0;
    const start = state.freeze.rowStart;
    for (let i = 0; i < state.freeze.rows; i++) {
      const index = start + i;
      const row = strip.querySelector(`.grid-row[data-row="${index}"]`);
      const height = state.rowHeights[index];
      if (row) {
        row.style.top = `${offset}px`;
        row.style.setProperty("--row-height", `${height}px`);
      }
      offset += height;
    }
    strip.style.top = `${state.rowOffsets[start]}px`;
    strip.style.height = `${offset}px`;
    strip.style.width = `${gridWidth()}px`;
    positionFreezeStrip();
  }

  function syncFrozenColumnOffsets() {
    if (!state.freeze.cols) return;
    for (let c = state.freeze.colStart; c < state.freeze.colStart + state.freeze.cols; c++) {
      const left = `${state.columnOffsets[c]}px`;
      for (const element of elements.gridInner.querySelectorAll(
        `.frozen-col[data-col="${c}"]:not(.grid-merge)`,
      ))
        element.style.left = left;
    }
    positionFrozenMerges();
  }

  function scrollCellIntoView(r, c) {
    const viewport = elements.gridViewport;
    const top = state.rowOffsets[r];
    const height = state.rowHeights[r];
    const left = state.columnOffsets[c];
    const width = state.columnWidths[c];
    if (!isFrozenRow(r) && height > 0) {
      const chromeTop = state.rowOffsets[0] + frozenRowHeight();
      const visibleTop = contentTop() + chromeTop;
      const visibleBottom = contentTop() + viewport.clientHeight;
      if (top < visibleTop) setContentTop(top - chromeTop);
      else if (top + height > visibleBottom)
        setContentTop(top + height - viewport.clientHeight);
    }
    if (!isFrozenCol(c) && width > 0) {
      const chromeLeft = ROW_LABEL_WIDTH + frozenColWidth();
      const visibleLeft = viewport.scrollLeft + chromeLeft;
      const visibleRight = viewport.scrollLeft + viewport.clientWidth;
      if (left < visibleLeft) viewport.scrollLeft = Math.max(0, left - chromeLeft);
      else if (left + width > visibleRight)
        viewport.scrollLeft = left + width - viewport.clientWidth;
    }
  }

  function cellText(cell) {
    if (!cell) return "";
    if ((cell.t === "s" || cell.t === "str") && cell.v != null)
      return String(cell.v);
    if (cell.w != null) return String(cell.w);
    if (cell.v != null) return String(cell.v);
    if (cell.f) return formulaText(cell);
    return "";
  }

  function showFormulas() {
    return Boolean(state.showFormulasBySheet[state.activeIndex]);
  }

  function formulaText(cell) {
    if (typeof cell?.f !== "string" || cell.f === "") return "";
    return cell.f.charAt(0) === "=" ? cell.f : `=${cell.f}`;
  }

  function activeSheetName() {
    return state.workbook?.SheetNames?.[state.activeIndex] || "";
  }

  // Whether a filter hides the row, or null when the file does not say.
  function rowIsFiltered(sheetName, r) {
    const index = state.workbook.SheetNames.indexOf(sheetName);
    const spans = state.filterSpansBySheet[index];
    if (!spans) return null;
    if (!spans.some((span) => r >= span.r1 && r <= span.r2)) return false;
    const known = ["xlsx", "xlsm", "xlsb"].includes(state.extension) || state.workbook.Sheets[sheetName]["!filtering"];
    return known ? true : null;
  }

  function createCalc(options) {
    return window.FormulaCalc.create(state.workbook, {
      maxRows: MAX_ROWS,
      maxCols: MAX_COLS,
      columnName,
      decodeRange: (ref) => XLSX.utils.decode_range(ref),
      format: (pattern, value, date1904) => XLSX.SSF.format(pattern, value, { date1904 }),
      tables: () => window.CellStyles.tables?.(state.workbook) || [],
      filtered: rowIsFiltered,
      ...options,
    });
  }

  function ensureCalc() {
    if (!state.workbook || !window.FormulaCalc) return null;
    state.calc ||= createCalc();
    return state.calc;
  }

  // Conditional formats follow the saved values, whether or not formulas are calculated.
  function conditionalFormatAt(r, c) {
    const rules = state.conditionalRulesBySheet[state.activeIndex];
    if (!rules?.length) return null;
    if (state.conditionalFormats?.rules !== rules) {
      const { sheet } = state;
      state.conditionalFormats = {
        rules,
        at: window.CellRules.create({
          rules,
          sheet: activeSheetName(),
          calc: createCalc({ saved: true }),
          eachValue: (visit) => {
            for (const [address, cell] of Object.entries(sheet)) {
              if (address[0] === "!" || cell?.v == null) continue;
              const place = XLSX.utils.decode_cell(address);
              visit(place.r, place.c, cell.t === "e" ? null : cell.v);
            }
          },
        }),
      };
    }
    return state.conditionalFormats.at(r, c);
  }

  // A null result means the cell is not a formula, or the formula could not be calculated.
  function calculatedText(cell, sheetName, r, c) {
    if (!state.calculate || !cell?.f || r == null || c == null) return null;
    const calc = ensureCalc();
    if (!calc) return null;
    return calc.text(sheetName || activeSheetName(), r, c);
  }

  // Formula view keeps the stored formula text. Calculation replaces saved values only while it is off.
  function displayText(cell, sheetName, r, c) {
    if (showFormulas()) {
      const formula = formulaText(cell);
      if (formula) return formula;
    }
    const calculated = calculatedText(cell, sheetName, r, c);
    if (calculated != null) return calculated;
    return cellText(cell);
  }

  function activeSheetHasFormulas() {
    if (!state.sheet || state.sheet["!text"]) return false;
    return state.cellKeys.some((key) => formulaText(state.sheet[key]));
  }

  // Calculates the sheet in short slices so the window keeps responding.
  // Resolves to false when the run was cancelled or another file was opened.
  async function warmActiveFormulas(run) {
    const { calc, sheet, cellKeys } = state;
    const name = activeSheetName();
    let sliceStart = performance.now();
    for (let index = 0; index < cellKeys.length; index++) {
      const key = cellKeys[index];
      if (!formulaText(sheet[key])) continue;
      const address = XLSX.utils.decode_cell(key);
      calc.text(name, address.r, address.c);
      if (performance.now() - sliceStart < 40) continue;
      const percent = Math.floor((index / cellKeys.length) * 100);
      $("calcButton").textContent = t("calc.working", { percent });
      await yieldToUi();
      if (run !== calcRun) return false;
      sliceStart = performance.now();
    }
    return true;
  }

  const placesBySheet = new WeakMap();

  /** The cells of the sheet in the order of the file, with their addresses, rows, and columns. */
  function cellPlaces() {
    let places = placesBySheet.get(state.sheet);
    if (!places) {
      const keys = state.sheet["!text"] ? [] : Object.keys(state.sheet).filter((key) => key[0] !== "!");
      const [rows, cols] = [new Int32Array(keys.length), new Int32Array(keys.length)];
      keys.forEach((key, index) => {
        const { r, c } = XLSX.utils.decode_cell(key);
        rows[index] = r;
        cols[index] = c;
      });
      places = { rows, cols, keys, cells: keys.map((key) => state.sheet[key]) };
      placesBySheet.set(state.sheet, places);
    }
    return places;
  }

  // Selection statistics use stored numbers while formula view is on.
  function rebuildStats() {
    if (!state.sheet || state.sheet["!text"]) {
      state.statCells = [];
      return;
    }
    const name = activeSheetName();
    const useCalc = state.calculate && !showFormulas() && state.calc;
    const cells = [];
    const { rows, cols, cells: known } = cellPlaces();
    for (let index = 0; index < known.length; index += 1) {
      const address = { r: rows[index], c: cols[index] };
      const cell = known[index];
      let text = cellText(cell);
      let number = cell?.t === "n" && Number.isFinite(Number(cell.v)) ? Number(cell.v) : null;
      if (useCalc && cell?.f) {
        const calculated = state.calc.text(name, address.r, address.c);
        if (calculated != null) {
          text = calculated;
          number = state.calc.number(name, address.r, address.c);
        }
      }
      if (text) cells.push({ r: address.r, c: address.c, number });
    }
    state.statCells = cells;
  }

  function cellFillColor(cell) {
    if (cell?.s?.patternType !== "solid") return null;
    const rgb = cell.s.fgColor?.rgb;
    return typeof rgb === "string" && /^(?:[0-9a-f]{6}|[0-9a-f]{8})$/i.test(rgb)
      ? `#${rgb.slice(-6)}`
      : null;
  }

  function yieldToUi() {
    return new Promise((resolve) => setTimeout(resolve, 0));
  }

  const unpackCells = (workbook) => window.CellPack.unpack(workbook, { remember: (sheet, places) => placesBySheet.set(sheet, places), pause: yieldToUi });

  function parseInWorker(input, options, kind) {
    return new Promise((resolve, reject) => {
      let worker;
      let settled = false;
      let timer = 0;
      const finish = (callback, value) => {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        try {
          worker?.terminate();
        } catch {
          // The worker has already stopped.
        }
        callback(value);
      };
      const parseHere = () => {
        void (async () => {
          try {
            const workbook = await window.BinarySheet.read(input, options, kind);
            await unpackCells(workbook);
            await window.BinarySheet.prepare(workbook, input, kind);
            finish(resolve, workbook);
          } catch (error) {
            finish(reject, error);
          }
        })();
      };
      try {
        worker = new Worker(`${BASE}parse-worker.js`);
      } catch {
        parseHere();
        return;
      }
      timer = setTimeout(parseHere, 120000);
      worker.onmessage = (event) => {
        if (event.data?.started) {
          // A file that stops the worker would stop the page as well.
          clearTimeout(timer);
          timer = setTimeout(() => finish(reject, new Error("The workbook takes too long.")), 300000);
          worker.onerror = (failed) => {
            failed.preventDefault();
            finish(reject, new Error(failed.message || "The workbook could not be parsed."));
          };
        } else if (event.data?.fallback) parseHere();
        else if (event.data?.error) finish(reject, new Error(event.data.error));
        else if (event.data?.workbook) {
          const { workbook } = event.data;
          clearTimeout(timer);
          void unpackCells(workbook)
            .then(() => (kind === "ods" ? window.BinarySheet.prepare(workbook, input, kind) : null))
            .then(() => finish(resolve, workbook), (error) => finish(reject, error));
        }
        else parseHere();
      };
      worker.onerror = (event) => {
        event.preventDefault();
        parseHere();
      };
      try {
        worker.postMessage({ input, options, kind });
      } catch {
        parseHere();
      }
    });
  }

  async function readFormatting(workbook) {
    const context = window.CellStyles.styleContext?.(workbook);
    if (!context) return null;
    const result = {
      sheets: [],
      rowStyles: [],
      columnStyles: [],
      richText: [],
      conditionalRules: [],
      tables: [],
      sparklines: [],
      defaultStyle: context.defaultStyle || {},
    };
    for (let index = 0; index < workbook.SheetNames.length; index++) {
      const part = window.CellStyles.extractSheet(context, index);
      result.sheets.push(part.cells);
      result.rowStyles.push(part.rows);
      result.columnStyles.push(part.columns);
      result.richText.push(part.runs);
      result.conditionalRules.push(part.rules);
      result.tables.push(part.tables);
      result.sparklines.push(part.sparklines);
      await yieldToUi();
    }
    return result;
  }

  function clearSearchIndex() {
    searchGeneration += 1;
    if (!state.workbook) {
      state.searchIndex = [];
      return;
    }
    state.searchIndex = state.workbook.SheetNames.map(() => undefined);
  }

  async function ensureSearchIndex(sheetIndex) {
    if (!state.workbook || state.searchIndex[sheetIndex] !== undefined) return;
    const generation = searchGeneration;
    const name = state.workbook.SheetNames[sheetIndex];
    const sheet = state.workbook.Sheets[name];
    if (state.calculate) ensureCalc();
    const built = await window.SearchIndex.build(sheet, {
      maxRows: MAX_ROWS,
      maxCols: MAX_COLS,
      columnName,
      cellText: (cell, coordinate) => {
        if (state.calculate && cell?.f && coordinate && state.calc) {
          const text = state.calc.text(name, coordinate.r, coordinate.c);
          if (text != null) return text;
        }
        return cellText(cell);
      },
      formulaText,
      decodeCell: (address) => XLSX.utils.decode_cell(address),
      yieldEvery: 4000,
      yield: yieldToUi,
    });
    if (generation !== searchGeneration || state.searchIndex[sheetIndex] !== undefined) return;
    state.searchIndex[sheetIndex] = built;
  }

  // The sheet that was open when the file was saved, unless it is hidden.
  function defaultSheetIndex(workbook) {
    const hidden = (index) => Boolean(workbook.Workbook?.Sheets?.[index]?.Hidden);
    const active = Number(workbook.Workbook?.WBView?.[0]?.activeTab) || 0;
    if (active > 0 && active < workbook.SheetNames.length && !hidden(active)) return active;
    return Math.max(0, workbook.SheetNames.findIndex((_, index) => !hidden(index)));
  }

  function captureView() {
    const chrome = state.rowOffsets[0] + frozenRowHeight();
    return {
      selected: state.selected,
      selectionAnchor: state.selectionAnchor,
      selectionScope: state.selectionScope,
      scrolled: contentTop() > 0,
      topRow: rowAtOffset(contentTop() + chrome),
      left: elements.gridViewport.scrollLeft,
    };
  }

  // Formatting arrives after the first paint. Keep the place the reader has
  // already moved to instead of returning to the top.
  function restoreView(view) {
    const { r, c } = view.selected;
    if (state.rowHeights[r] > 0 && state.columnWidths[c] > 0) {
      state.selected = view.selected;
      state.selectionAnchor = view.selectionAnchor;
      state.selectionScope = view.selectionScope;
      updateSelectionBar();
      syncSelectionClasses();
    }
    if (view.scrolled)
      setContentTop(state.rowOffsets[view.topRow] - state.rowOffsets[0] - frozenRowHeight());
    elements.gridViewport.scrollLeft = view.left;
    scheduleRender();
  }

  async function readTextWorkbook(buffer, ext, textOptions) {
    const { text, delimiter } = window.CsvText.prepareText(buffer, ext, textOptions);
    const reader = window.CsvText.openReader(text, delimiter, {
      maxRows: MAX_TEXT_ROWS,
      maxCols: MAX_COLS,
    });
    while (!reader.read(20000).done) await yieldToUi();
    const parsed = reader.result();
    const shownRows = Math.max(parsed.rows.length, 1);
    const shownCols = Math.max(Math.min(parsed.cols, MAX_COLS), 1);
    return {
      SheetNames: ["Sheet1"],
      Sheets: {
        Sheet1: {
          "!ref": `A1:${columnName(shownCols - 1)}${shownRows}`,
          "!text": parsed,
        },
      },
    };
  }

  function loadScript(source) {
    return new Promise((resolve, reject) => {
      const script = document.createElement("script");
      script.src = source;
      script.onload = resolve;
      script.onerror = () => reject(new Error(`Could not load ${source}`));
      document.head.append(script);
    });
  }

  function unlockInWorker(bytes, kind, password) {
    return new Promise((resolve, reject) => {
      const unlockHere = () => window.SheetUnlock.open(bytes, kind, password).then(resolve, reject);
      let worker;
      try {
        worker = new Worker(`${BASE}unlock-worker.js`);
      } catch {
        unlockHere();
        return;
      }
      worker.onmessage = ({ data }) => {
        worker.terminate();
        if (data.bytes) resolve(data.bytes);
        else reject(Object.assign(new Error(data.message), { code: data.code }));
      };
      worker.onerror = (event) => {
        event.preventDefault();
        worker.terminate();
        unlockHere();
      };
      worker.postMessage({ bytes, kind, password });
    });
  }

  let answerPassword = null;

  function closePassword(answer) {
    const resolve = answerPassword;
    answerPassword = null;
    $("passwordInput").value = "";
    if ($("passwordDialog").open) $("passwordDialog").close();
    resolve?.(answer);
  }

  // Resolves to the typed password, or to null when the reader gives up or
  // opens another file.
  function askPassword(name, message) {
    closePassword(null);
    $("passwordLabel").textContent = t("password.label", { name });
    $("passwordError").textContent = message;
    elements.toast.classList.add("hidden");
    $("passwordDialog").showModal();
    return new Promise((resolve) => {
      answerPassword = resolve;
    });
  }

  // The bytes of a protected file without its password. Null means the reader
  // gave up, and undefined that the file has no protection.
  async function unlockFile(file, buffer, replaced) {
    if (!window.SheetUnlock) await loadScript(`${BASE}vendor/unlock.js`);
    const bytes = new Uint8Array(buffer);
    const kind = await window.SheetUnlock.lockOf(bytes);
    if (!kind) return undefined;
    // Some protected files are meant to open without a question.
    const known = [file.sheetviewPassword, window.SheetUnlock.OPEN_TO_ALL].filter(Boolean);
    let message = "";
    while (!replaced()) {
      const fromReader = !known.length;
      const password = fromReader ? await askPassword(file.name, message) : known.shift();
      if (password === null || replaced()) return null;
      if (fromReader) showToast(t("password.working"), false, 60000);
      try {
        const result = await unlockInWorker(bytes, kind, password);
        file.sheetviewPassword = password;
        return result.buffer;
      } catch (error) {
        if (error.code === "unsupported") throw new Error("unsupported protection");
        if (error.code !== "wrong") throw error;
        if (fromReader) message = t("password.wrong");
      }
    }
    return null;
  }

  async function openFile(file, textOptions = {}) {
    if (!file) return;
    const ext = extension(file.name);
    if (!ACCEPTED.has(ext)) {
      showToast(t("file.bad"), true);
      return;
    }
    if (file.size > MAX_FILE_BYTES) {
      showToast(t("file.large"), true);
      return;
    }
    // A file chosen later wins, even when an earlier one finishes loading last.
    const openToken = ++state.openToken;
    const replaced = () => openToken !== state.openToken;
    closePassword(null);
    showToast(t("file.opening"), false, 30000);
    try {
      const buffer = await file.arrayBuffer();
      if (ext === "cell") {
        const header = new Uint8Array(buffer, 0, Math.min(buffer.byteLength, 8));
        const isZip = header[0] === 0x50 && header[1] === 0x4b;
        const isCompound = header[0] === 0xd0 && header[1] === 0xcf;
        if (!isZip && !isCompound) throw new Error("not a HanCell workbook");
      }
      await yieldToUi();
      const isText = TEXT_EXTENSIONS.includes(ext);
      const parse = (input) => parseInWorker(input, {
        type: "array",
        cellFormula: true,
        cellText: true,
        cellComments: true,
        // HanCell rich text can include hs:size, which SheetJS cannot render as HTML.
        cellHTML: false,
        cellStyles: true,
        bookFiles: ["xlsx", "xlsm", "xlsb", "cell", "xls"].includes(ext),
      }, ext);
      let workbook;
      if (isText) workbook = await readTextWorkbook(buffer, ext, textOptions);
      else {
        try {
          workbook = await parse(buffer);
        } catch (error) {
          if (replaced()) return;
          const unlocked = await unlockFile(file, buffer, replaced);
          if (unlocked === undefined) throw error;
          if (unlocked === null) {
            if (!replaced()) elements.toast.classList.add("hidden");
            return;
          }
          workbook = await parse(unlocked);
        }
      }
      if (!workbook.SheetNames || workbook.SheetNames.length === 0)
        throw new Error("no sheets");
      // Tabs without cells of their own, such as a macro module, are shown as empty sheets.
      for (const name of workbook.SheetNames) workbook.Sheets[name] ||= {};
      await yieldToUi();
      if (replaced()) return;
      state.objectUrls.forEach((url) => URL.revokeObjectURL(url));
      state.objectsBySheet = [];
      state.objectUrls = [];
      state.stylesBySheet = [];
      state.rowStylesBySheet = [];
      state.columnStylesBySheet = [];
      state.richTextBySheet = [];
      state.conditionalRulesBySheet = [];
      state.tableLooksBySheet = [];
      state.sparklinesBySheet = [];
      state.conditionalFormats = null;
      state.defaultCellStyle = {};
      state.freezeBySheet = [];
      state.outlineInfo = [];
      state.outlineBySheet = [];
      state.filterSpansBySheet = [];
      state.threadsBySheet = [];
      state.pivotsBySheet = [];
      state.sheetVisibility = [];
      state.validationsBySheet = [];
      searchGeneration += 1;
      state.searchIndex = workbook.SheetNames.map(() => undefined);
      state.revealHiddenBySheet = [];
      state.showFormulasBySheet = [];
      cancelCalculation();
      state.calculate = false;
      state.calc = null;
      state.extension = ext;
      state.textOptions = textOptions;
      const recall = window.SessionStore.recall(file);
      const recalledSheet = recall?.sheet ? workbook.SheetNames.indexOf(recall.sheet) : -1;
      state.viewQuery = recall?.viewQuery || "";
      state.zoom = ZOOMS.includes(recall?.zoom) ? recall.zoom : 1;
      updateZoomControls();
      $("viewFilter").value = state.viewQuery;
      state.file = file;
      state.workbook = workbook;
      state.activeIndex = recalledSheet >= 0 ? recalledSheet : defaultSheetIndex(workbook);
      $("fileName").textContent = file.name;
      document.querySelector(".file-icon").textContent =
        isText ? "C" : ext === "cell" ? "H" : "X";
      updateFileMeta();
      updateFileControls();
      $("fileName").title = file.name;
      document.title = `${file.name} — Sheetview`;
      tauriInvoke?.("set_window_title", { name: file.name }).catch((error) =>
        console.warn("Could not set the window title:", error));
      elements.empty.classList.add("hidden");
      elements.viewer.classList.remove("hidden");
      activateSheet(state.activeIndex);
      elements.toast.classList.add("hidden");
      renderRecentFiles();
      if (isText || !(await loadWorkbookExtras(workbook, ext))) return;
      const view = captureView();
      activateSheet(state.activeIndex, { preserveSearch: true });
      restoreView(view);
    } catch (error) {
      if (replaced()) return;
      console.error("Failed to open file:", error);
      if (/password|encrypt|protection/i.test(error?.message || "")) showToast(t("file.password"), true, 11000);
      else if (ext === "cell") showToast(t("file.cellFail"), true, 11000);
      else showToast(t("file.failDetail"), true, 7000);
    }
  }

  // Resolves to false when another file was opened in the meantime.
  async function loadWorkbookExtras(workbook, ext) {
    let objects = { sheets: [], urls: [] };
    if (["xlsx", "xlsm", "xlsb", "cell", "xls", "ods"].includes(ext)) {
      try {
        objects = window.CellObjects.extract(workbook);
      } catch (error) {
        console.warn("Failed to read embedded objects:", error);
      }
    }
    let cellStyles = null;
    if (["xlsx", "xlsm", "xlsb", "cell", "xls", "ods"].includes(ext)) {
      try {
        cellStyles = await readFormatting(workbook);
      } catch (error) {
        console.warn("Failed to read workbook formatting:", error);
      }
    }
    if (state.workbook !== workbook) {
      objects.urls.forEach((url) => URL.revokeObjectURL(url));
      return false;
    }
    state.objectsBySheet = objects.sheets;
    state.objectUrls = objects.urls;
    state.stylesBySheet = cellStyles?.sheets || [];
    state.rowStylesBySheet = cellStyles?.rowStyles || [];
    state.columnStylesBySheet = cellStyles?.columnStyles || [];
    state.richTextBySheet = cellStyles?.richText || [];
    state.conditionalRulesBySheet = cellStyles?.conditionalRules || [];
    state.tableLooksBySheet = cellStyles?.tables || [];
    state.sparklinesBySheet = cellStyles?.sparklines || [];
    state.defaultCellStyle = cellStyles?.defaultStyle || {};
    state.freezeBySheet = window.CellStyles.freezePanes(workbook);
    state.outlineInfo = window.CellStyles.outlines?.(workbook) || [];
    state.filterSpansBySheet = window.CellStyles.filters?.(workbook) || [];
    state.threadsBySheet = window.CellStyles.threads?.(workbook) || [];
    state.pivotsBySheet = window.CellStyles.pivots?.(workbook) || [];
    state.sheetVisibility = window.CellStyles.sheetStates?.(workbook) || [];
    state.validationsBySheet = window.CellStyles.validations?.(workbook) || [];
    if (state.calc) {
      // Filters and tables are known only now, and results may depend on them.
      cancelCalculation();
      state.calc = null;
      if (state.calculate) ensureCalc();
    }
    return true;
  }

  function sheetCellText(r, c) {
    const textRows = state.sheet?.["!text"]?.rows;
    if (textRows) return textRows[r]?.[c] || "";
    return displayText(state.sheet?.[`${columnName(c)}${r + 1}`], activeSheetName(), r, c);
  }

  function applyViewFilter() {
    const cols = Math.min(state.colCount, Math.max(state.actualCols, 1));
    state.viewHiddenRows = viewHiddenRows(state.rowCount, cols, state.viewQuery, sheetCellText);
    const hidden = state.viewHiddenRows.filter(Boolean).length;
    const input = $("viewFilter");
    input.title = hidden
      ? t("filter.hides", { rows: countLabel(hidden, "row") })
      : t("filter.title");
  }

  function refreshViewFilter() {
    applyViewFilter();
    applyHiddenBases();
    applyFreezeLayout(state.freeze);
    renderGridStructure();
    renderRows();
    updateDimensionText();
  }

  function rememberView() {
    if (!state.file || !state.workbook) return;
    window.SessionStore.remember(state.file, {
      sheet: state.workbook.SheetNames[state.activeIndex] || "",
      zoom: state.zoom,
      viewQuery: state.viewQuery,
      path: state.file.sheetviewPath || "",
    });
  }

  function renderRecentFiles() {
    const host = $("recentList");
    const wrap = $("recentFiles");
    if (state.workbook) return;
    const entries = window.SessionStore.list();
    wrap.classList.toggle("hidden", entries.length === 0);
    host.replaceChildren();
    for (const entry of entries) {
      const button = document.createElement("button");
      button.type = "button";
      button.className = "recent-file";
      button.textContent = entry.name;
      button.title = entry.path || t("recent.choose");
      button.addEventListener("click", () => openRecent(entry));
      host.append(button);
    }
  }

  function formatBytes(bytes) {
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1048576) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / 1048576).toFixed(1)} MB`;
  }

  function updateFileMeta() {
    if (!state.file || !state.workbook) return;
    $("fileMeta").textContent =
      `${formatBytes(state.file.size)} · ${countLabel(state.workbook.SheetNames.length, "sheet")} · ${state.extension === "cell" ? t("file.meta.cell") : t("file.meta.readonly")}`;
  }

  // Controls that depend on the kind of file and on how it was opened.
  function updateFileControls() {
    const isText = TEXT_EXTENSIONS.includes(state.extension);
    $("textOptions").classList.toggle("hidden", !isText);
    $("textEncoding").value = state.textOptions.encoding || "";
    $("textDelimiter").value = state.textOptions.delimiter || "";
    $("reloadButton").classList.toggle("hidden", !tauriInvoke || !state.file?.sheetviewPath);
  }

  function activateSheet(index, options = {}) {
    finishPointerInteraction();
    state.measureToken++;
    state.activeIndex = index;
    const name = state.workbook.SheetNames[index];
    state.sheet = state.workbook.Sheets[name];
    state.threads = state.threadsBySheet[index] || new Map();
    state.pivots = state.pivotsBySheet[index] || [];
    const textGrid = state.sheet["!text"];
    const places = cellPlaces();
    state.cellKeys = places.keys;
    state.valueCellCount = textGrid ? textGrid.storedValues : 0;
    state.filledCellCount = 0;
    state.statCells = [];
    let maxRow = textGrid ? textGrid.totalRows - 1 : -1,
      maxCol = textGrid ? textGrid.cols - 1 : -1;
    if (!textGrid) for (let place = 0; place < state.cellKeys.length; place += 1) {
      const key = state.cellKeys[place];
      const address = { r: places.rows[place], c: places.cols[place] };
      maxRow = Math.max(maxRow, address.r);
      maxCol = Math.max(maxCol, address.c);
      const cell = places.cells[place];
      if (cellText(cell)) state.valueCellCount++;
      const formatting = formattingAt(key, address.r, address.c, cell);
      if (cellFillColor(cell) || formatting?.backgroundColor ||
          (formatting?.backgroundPattern && formatting.backgroundPattern !== "none") ||
          formatting?.backgroundBar)
        state.filledCellCount++;
    }
    rebuildStats();
    if (!textGrid && maxRow < 0 && state.sheet["!ref"]) {
      try {
        const range = XLSX.utils.decode_range(state.sheet["!ref"]);
        maxRow = range.e.r;
        maxCol = range.e.c;
      } catch {
        // Keep the default grid for a malformed empty-sheet range.
      }
    }
    const sheetObjects = state.objectsBySheet[index];
    if (sheetObjects) {
      maxRow = Math.max(maxRow, sheetObjects.maxRow);
      maxCol = Math.max(maxCol, sheetObjects.maxCol);
    }
    for (const address of state.threads.keys()) {
      const pos = XLSX.utils.decode_cell(address);
      if (pos.r >= MAX_ROWS || pos.c >= MAX_COLS) continue;
      maxRow = Math.max(maxRow, pos.r);
      maxCol = Math.max(maxCol, pos.c);
    }
    state.actualRows = maxRow + 1;
    state.actualCols = maxCol + 1;
    const narrowColumns = (state.sheet["!cols"] || [])
      .slice(0, 100)
      .filter((col) => col && !col.hidden && col.wpx > 0 && col.wpx <= 32).length;
    const compactGrid = state.filledCellCount >= 20 && narrowColumns >= 12;
    state.compactGrid = compactGrid;
    state.rowHeight = compactGrid ? 26 : ROW_HEIGHT;
    const rowCap = textGrid ? MAX_TEXT_ROWS : MAX_ROWS;
    state.rowCount = Math.min(rowCap, Math.max(30, state.actualRows));
    state.colCount = Math.min(MAX_COLS, Math.max(12, state.actualCols));
    initializeRowOffsets();
    const sourceRows = state.sheet["!rows"] || [];
    for (let r = 0; r < Math.min(state.rowCount, sourceRows.length); r++) {
      const height = sourceRows[r]?.hpt > 0
        ? Number(sourceRows[r].hpt) * 4 / 3
        : Number(sourceRows[r]?.hpx);
      if (height > 0) state.rowHeights[r] = Math.max(MIN_ROW_HEIGHT, Math.min(MAX_ROW_HEIGHT, Math.round(height)));
    }
    state.columnWidths = Array(state.colCount).fill(compactGrid ? 26 : COL_WIDTH);
    const sourceColumns = state.sheet["!cols"] || [];
    for (let c = 0; c < Math.min(state.colCount, sourceColumns.length); c++) {
      const width = sourceColumns[c]?.wpx > 0
        ? Number(sourceColumns[c].wpx)
        : Number(sourceColumns[c]?.wch) * 7 + 5;
      if (width > 0) state.columnWidths[c] = Math.max(MIN_COL_WIDTH, Math.min(MAX_COL_WIDTH, Math.round(width)));
    }
    const measure = document.createElement("canvas").getContext("2d");
    const deferWrap = state.cellKeys.length > 8000;
    if (measure && !deferWrap) applyWrappedHeights(measure, state.columnWidths, sourceRows);
    state.rowHidden = Array(state.rowCount).fill(false);
    state.colHidden = Array(state.colCount).fill(false);
    for (let r = 0; r < Math.min(state.rowCount, sourceRows.length); r++)
      if (sourceRows[r]?.hidden) state.rowHidden[r] = true;
    for (let c = 0; c < Math.min(state.colCount, sourceColumns.length); c++)
      if (sourceColumns[c]?.hidden) state.colHidden[c] = true;
    state.rowLevels = Array(state.rowCount).fill(0);
    state.colLevels = Array(state.colCount).fill(0);
    for (let r = 0; r < Math.min(state.rowCount, sourceRows.length); r++)
      state.rowLevels[r] = Number(sourceRows[r]?.level) || 0;
    for (let c = 0; c < Math.min(state.colCount, sourceColumns.length); c++)
      state.colLevels[c] = Number(sourceColumns[c]?.level) || 0;
    const outline = state.outlineInfo[index] || {
      above: false, left: false, rowCollapsed: [], colCollapsed: [],
    };
    state.rowGroups = buildGroups(state.rowLevels, !outline.above);
    state.colGroups = buildGroups(state.colLevels, !outline.left);
    const saved = state.outlineBySheet[index];
    const rowMarks = outline.rowCollapsed.length ? new Set(outline.rowCollapsed) : null;
    const colMarks = outline.colCollapsed.length ? new Set(outline.colCollapsed) : null;
    const initialRows = state.rowGroups.map((group) =>
      groupStartsCollapsed(group, state.rowLevels, state.rowHidden, rowMarks));
    const initialCols = state.colGroups.map((group) =>
      groupStartsCollapsed(group, state.colLevels, state.colHidden, colMarks));
    state.rowManualHidden = manualHiddenFlags(
      state.rowHidden, coveredByCollapsed(state.rowCount, state.rowGroups, initialRows));
    state.colManualHidden = manualHiddenFlags(
      state.colHidden, coveredByCollapsed(state.colCount, state.colGroups, initialCols));
    state.rowGroupCollapsed = saved?.rows?.length === initialRows.length
      ? saved.rows.slice() : initialRows;
    state.colGroupCollapsed = saved?.cols?.length === initialCols.length
      ? saved.cols.slice() : initialCols;
    applyOutlineFlags();
    state.filterSpans = state.filterSpansBySheet[index] || [];
    state.naturalRowHeights = state.rowHeights.slice();
    state.naturalColumnWidths = state.columnWidths.slice();
    applyViewFilter();
    applyHiddenBases();
    applyFreezeLayout(state.freezeBySheet[index]);
    const origin = {
      r: firstVisibleIndex(state.rowHeights),
      c: firstVisibleIndex(state.columnWidths),
    };
    state.selected = origin;
    state.selectionAnchor = { ...origin };
    state.selectionScope = "cells";
    if (!options.preserveSearch) {
      cancelSearch();
      state.matches = [];
      state.matchIndex = -1;
      state.query = "";
      elements.search.value = "";
      elements.searchCount.textContent = "";
      elements.searchCount.title = "";
      state.searchTruncated = false;
    }
    updateDimensionText();
    $("footerCount").textContent = state.filledCellCount
      ? `${countLabel(state.valueCellCount, "value")} · ${countLabel(state.filledCellCount, "filled")}`
      : countLabel(state.valueCellCount, "cell");
    renderSheetObjects();
    renderTabs();
    renderGridStructure();
    setContentTop(0);
    elements.gridViewport.scrollLeft = 0;
    updateSelectionBar();
    updateFreezeButton();
    updateHiddenButton();
    updateFilterNotice();
    updatePivotNotice();
    updateOutlineControls();
    updateFormulaButton();
    updateCalcButton();
    renderRows();
    updateLimitNotice();
    rememberView();
    if (deferWrap) measureWrappedHeightsLater(state.measureToken, sourceRows);
  }

  function applyWrappedHeights(measure, widths, sourceRows) {
    let changed = false;
    for (const key of state.cellKeys) {
      const { r, c } = XLSX.utils.decode_cell(key);
      if (r >= state.rowCount || c >= state.colCount || sourceRows[r]?.hpt > 0 || sourceRows[r]?.hpx > 0)
        continue;
      const formatting = formattingAt(key, r, c, state.sheet[key]);
      if (formatting?.whiteSpace !== "pre-wrap") continue;
      const value = cellText(state.sheet[key]);
      if (!value) continue;
      const size = formatting.fontSize?.endsWith("pt")
        ? parseFloat(formatting.fontSize) * 4 / 3 : parseFloat(formatting.fontSize) || 13;
      measure.font = `${formatting.fontStyle || "normal"} ${formatting.fontWeight || "400"} ${size}px ${formatting.fontFamily || "sans-serif"}`;
      const available = Math.max(1, (widths[c] || COL_WIDTH) - 20);
      const lines = value.split(/\r\n|\r|\n/).reduce((count, line) =>
        count + Math.max(1, Math.ceil(measure.measureText(line).width / available)), 0);
      const height = Math.min(MAX_ROW_HEIGHT, Math.ceil(lines * size * 1.4 + 12));
      if (height > state.rowHeights[r]) {
        state.rowHeights[r] = height;
        changed = true;
      }
    }
    return changed;
  }

  async function measureWrappedHeightsLater(token, sourceRows) {
    const measure = document.createElement("canvas").getContext("2d");
    if (!measure) return;
    const widths = state.naturalColumnWidths;
    const keys = state.cellKeys;
    const { rows, cols, cells } = cellPlaces();
    let changed = false;
    for (let index = 0; index < keys.length; index++) {
      if (token !== state.measureToken) return;
      const key = keys[index];
      const [r, c] = [rows[index], cols[index]];
      if (r >= state.rowCount || c >= state.colCount || sourceRows[r]?.hpt > 0 || sourceRows[r]?.hpx > 0)
        continue;
      const formatting = formattingAt(key, r, c, cells[index]);
      if (formatting?.whiteSpace !== "pre-wrap") continue;
      const value = cellText(cells[index]);
      if (!value) continue;
      const size = formatting.fontSize?.endsWith("pt")
        ? parseFloat(formatting.fontSize) * 4 / 3 : parseFloat(formatting.fontSize) || 13;
      measure.font = `${formatting.fontStyle || "normal"} ${formatting.fontWeight || "400"} ${size}px ${formatting.fontFamily || "sans-serif"}`;
      const available = Math.max(1, (widths[c] || COL_WIDTH) - 20);
      const lines = value.split(/\r\n|\r|\n/).reduce((count, line) =>
        count + Math.max(1, Math.ceil(measure.measureText(line).width / available)), 0);
      const height = Math.min(MAX_ROW_HEIGHT, Math.ceil(lines * size * 1.4 + 12));
      if (height > (state.naturalRowHeights[r] || 0)) {
        state.naturalRowHeights[r] = height;
        changed = true;
      }
      if (index % 500 === 499) await yieldToUi();
    }
    if (!changed || token !== state.measureToken) return;
    applyHiddenBases();
    applyFreezeLayout(state.freeze);
    renderGridStructure();
    renderRows();
  }

  function renderSheetObjects() {
    const objects = state.objectsBySheet[state.activeIndex] || {
      items: [],
      plainShapes: 0,
    };
    const hasValues = state.valueCellCount > 0;
    elements.sheetNotice.classList.toggle("hidden", hasValues);
    if (!hasValues) {
      elements.sheetNotice.textContent = state.filledCellCount
        ? objects.items.length
          ? t("empty.both")
          : t("empty.fills")
        : objects.items.length
          ? t("empty.objects")
          : t("empty.cells");
    }
    // Shapes without text are only on the grid.
    const listed = objects.items.filter((item) => item.type !== "shape");
    const total = listed.length + objects.plainShapes;
    elements.sheetObjects.classList.toggle("hidden", total === 0);
    elements.sheetObjects.open = !hasValues && total > 0;
    elements.sheetObjectsSummary.textContent = t("objects", { n: countLabel(total, "object") });
    elements.sheetObjectList.replaceChildren();
    for (const item of listed) {
      const card = document.createElement("div");
      card.className = "sheet-object-card";
      const location = document.createElement("small");
      location.textContent = `${columnName(item.col)}${item.row + 1}`;
      card.append(location);
      if (item.type === "image") {
        const picture = document.createElement("img");
        picture.src = item.url;
        picture.alt = item.name;
        picture.loading = "lazy";
        card.append(picture);
        const caption = document.createElement("span");
        caption.textContent = item.name;
        card.append(caption);
      } else if (item.chartData) {
        card.append(chartGraphic(item.chartData));
        const caption = document.createElement("span");
        caption.textContent = item.name || item.chartData.title || t("chart");
        card.append(caption);
      } else {
        if (item.type === "text") {
          const text = document.createElement("div");
          text.className = "sheet-object-text";
          appendTextRuns(text, item);
          card.append(text);
        } else {
          const text = document.createElement("span");
          text.textContent = t("chart.missing", { name: item.name || t("chart") });
          card.append(text);
        }
      }
      elements.sheetObjectList.append(card);
    }
    if (objects.plainShapes) {
      const note = document.createElement("p");
      note.className = "sheet-objects-note";
      note.textContent = t(objects.plainShapes === 1 ? "shapes.one" : "shapes.many", {
        n: countLabel(objects.plainShapes, "shape"),
      });
      elements.sheetObjectList.append(note);
    }
  }

  function renderTabs() {
    elements.tabs.replaceChildren();
    state.workbook.SheetNames.forEach((name, index) => {
      const visibility = state.sheetVisibility[index] || "visible";
      const tab = document.createElement("button");
      tab.type = "button";
      tab.role = "tab";
      tab.className = `sheet-tab${index === state.activeIndex ? " active" : ""}`;
      if (visibility === "hidden") tab.classList.add("sheet-hidden");
      if (visibility === "veryHidden") tab.classList.add("sheet-very-hidden");
      tab.textContent = name;
      tab.title = visibility === "hidden"
        ? t("tab.hidden", { name })
        : visibility === "veryHidden"
          ? t("tab.veryHidden", { name })
          : name;
      if (visibility !== "visible") {
        const mark = document.createElement("span");
        mark.className = "sheet-tab-mark";
        mark.textContent = visibility === "veryHidden" ? t("mark.veryHidden") : t("mark.hidden");
        tab.append(document.createTextNode(" "), mark);
      }
      tab.setAttribute("aria-selected", String(index === state.activeIndex));
      tab.tabIndex = index === state.activeIndex ? 0 : -1;
      tab.addEventListener("click", () => {
        if (index !== state.activeIndex) activateSheet(index, { preserveSearch: true });
      });
      elements.tabs.append(tab);
    });
  }

  function renderGridStructure() {
    const top = contentTop();
    elements.gridInner.replaceChildren();
    elements.gridInner.style.setProperty("--row-height", `${headerHeight()}px`);
    elements.gridInner.style.setProperty("--grid-zoom", String(state.zoom));
    elements.gridInner.style.setProperty("--cell-padding", state.compactGrid ? "2px" : "10px");
    elements.gridInner.style.setProperty("--cell-vertical-padding", state.compactGrid ? "2px" : "6px");
    elements.gridInner.style.width = `${gridWidth()}px`;
    updateScrollScale();
    const header = document.createElement("div");
    header.className = "grid-header";
    header.style.width = `${gridWidth()}px`;
    const corner = document.createElement("div");
    corner.className = "grid-corner";
    corner.title = t("select.all");
    corner.addEventListener("pointerdown", (event) => {
      if (event.button !== 0) return;
      event.preventDefault();
      selectAll();
    });
    header.append(corner);
    elements.gridInner.append(header);
    setContentTop(top);
  }

  function renderColumnHeader() {
    const header = elements.gridInner.querySelector(".grid-header");
    if (!header) return;
    header.querySelectorAll(".grid-column, .grid-spacer").forEach((node) => node.remove());
    const bounds = selectionBounds();
    const wholeColumns = state.selectionScope === "columns" ||
      state.selectionScope === "all";
    appendVisibleColumns(header, (c, frozen, edge) => {
      const label = document.createElement("div");
      label.className = "grid-column";
      for (const name of concealmentMarks(c, state.colConcealed)) label.classList.add(name);
      label.style.width = `${state.columnWidths[c]}px`;
      label.dataset.col = String(c);
      if (frozen) {
        label.classList.add("frozen-col");
        label.style.left = `${state.columnOffsets[c]}px`;
        if (edge) label.classList.add("frozen-edge");
      }
      if (wholeColumns && c >= bounds.firstCol && c <= bounds.lastCol)
        label.classList.add("selected");
      label.title = t("select.column", { name: columnName(c) });
      label.setAttribute("aria-label", t("select.column", { name: columnName(c) }));
      label.append(document.createTextNode(columnName(c)));
      appendOutlineToggle(label, "col", c);
      label.addEventListener("pointerdown", (event) => {
        if (event.button !== 0 || event.target !== label) return;
        event.preventDefault();
        event.stopPropagation();
        selectColumn(c);
        headerSelectionDrag = {
          kind: "columns",
          anchor: c,
          pointerId: event.pointerId,
        };
      });
      const handle = document.createElement("div");
      handle.className = "column-resize-handle";
      handle.dataset.col = String(c);
      handle.title = t("resize.column", { name: columnName(c) });
      handle.setAttribute("aria-label", t("resize.column", { name: columnName(c) }));
      handle.addEventListener("pointerdown", startColumnResize);
      handle.addEventListener("dblclick", (event) => {
        event.preventDefault();
        event.stopPropagation();
        finishPointerInteraction();
        autoFitColumn(c);
      });
      label.append(handle);
      return label;
    });
  }

  function cellByPosition(r, c) {
    if (!state.sheet || r < 0 || c < 0) return null;
    const text = state.sheet["!text"];
    if (text) {
      const value = text.rows[r]?.[c];
      if (!value) return null;
      return { t: "s", v: value, w: value };
    }
    return state.sheet[`${columnName(c)}${r + 1}`] || null;
  }

  function formattingAt(address, r, c) {
    let base = state.stylesBySheet[state.activeIndex]?.get(address) ||
      state.rowStylesBySheet[state.activeIndex]?.get(r) ||
      state.columnStylesBySheet[state.activeIndex]?.get(c) ||
      state.defaultCellStyle;
    for (const table of state.tableLooksBySheet[state.activeIndex] || []) {
      if (r < table.r1 || r > table.r2) continue;
      if (table.countedFor !== state.layoutVersion) {
        table.countedFor = state.layoutVersion;
        table.skipped = window.TableStyles.skippedRows(table, (row) => state.viewHiddenRows[row] || (!revealHidden() && state.rowConcealed[row]));
      }
      const look = window.TableStyles.at(table, r, c, table.skipped);
      if (look) base = window.TableStyles.under(base, state.defaultCellStyle, look);
    }
    const conditional = conditionalFormatAt(r, c);
    return conditional ? { ...base, ...conditional } : base;
  }

  function sparklineGraphic(item) {
    if (item.markup === undefined) {
      const valuesAt = (text) => {
        const source = text.includes("!") ? text : `'${activeSheetName().replace(/'/g, "''")}'!${text}`;
        return window.CellObjects.cellsOf(state.workbook, source).map((cell) => (cell?.t === "n" ? cell.v : null));
      };
      const limits = {};
      if (item.sameLow || item.sameHigh) {
        // The list belongs to the whole group, so the limits are counted once.
        item.shared.limits ||= item.shared.flatMap(valuesAt).reduce(([low, high], value) =>
          (value == null ? [low, high] : [Math.min(low, value), Math.max(high, value)]), [Infinity, -Infinity]);
        if (item.sameLow) limits.low = item.shared.limits[0];
        if (item.sameHigh) limits.high = item.shared.limits[1];
      }
      item.markup = window.ChartView.sparkline({ ...item, ...limits, ...(item.days ? { dates: valuesAt(item.days) } : {}) }, valuesAt(item.source));
    }
    const graphic = document.createElement("span");
    graphic.className = "cell-sparkline";
    graphic.innerHTML = item.markup;
    return graphic;
  }

  function createGridCell(r, c, matchSet, bounds) {
    const address = `${columnName(c)}${r + 1}`;
    const cell = cellByPosition(r, c);
    const stored = cellText(cell);
    const showingFormula = showFormulas() && formulaText(cell) !== "";
    const calculated = showingFormula ? null : calculatedText(cell, activeSheetName(), r, c);
    const shown = showingFormula ? formulaText(cell) : (calculated != null ? calculated : stored);
    const element = document.createElement("div");
    element.className = "grid-cell";
    for (const name of concealmentMarks(c, state.colConcealed)) element.classList.add(name);
    element.style.width = `${state.columnWidths[c]}px`;
    element.dataset.row = String(r);
    element.dataset.col = String(c);
    const numeric = !showingFormula && (
      calculated != null
        ? state.calc.number(activeSheetName(), r, c) != null
        : cell?.t === "n"
    );
    if (numeric) element.classList.add("is-number");
    if (showingFormula) element.classList.add("shows-formula");
    const fill = cellFillColor(cell);
    if (fill) element.style.setProperty("--cell-fill", fill);
    const formatting = formattingAt(address, r, c);
    for (const [property, item] of Object.entries(formatting || {})) {
      if (property === "backgroundColor") element.style.setProperty("--cell-fill", item);
      else if (property === "backgroundPattern") element.style.setProperty("--cell-pattern", item);
      else if (property === "backgroundBar") element.style.setProperty("--cell-databar", item);
      else if (property === "diagonalUp") element.style.setProperty("--cell-diagonal-up", item);
      else if (property === "diagonalDown") element.style.setProperty("--cell-diagonal-down", item);
      else if (property === "fontSize") element.style.fontSize = scaledFontSize(item);
      else if (["rotation", "shrinkToFit", "icon", "iconColor", "hideValue"].includes(property)) continue;
      else element.style[property] = item;
    }
    if (showingFormula) element.style.textAlign = "left";
    if (inSelection(r, c, bounds)) element.classList.add("selected");
    if (state.selected.r === r && state.selected.c === c)
      element.classList.add("selection-focus");
    if (matchSet.has(address)) element.classList.add("search-hit");
    const content = document.createElement("span");
    content.className = "cell-content";
    if (formatting?.icon) {
      const icon = document.createElement("span");
      icon.className = "cell-icon";
      icon.setAttribute("aria-hidden", "true");
      icon.style.color = formatting.iconColor;
      icon.textContent = formatting.icon;
      content.append(icon);
    }
    const runs = state.richTextBySheet[state.activeIndex]?.get(address);
    if (formatting?.hideValue && !showingFormula) {
      // Icon-only conditional formatting still keeps the value in the formula bar.
    } else if (!showingFormula && calculated == null && runs && runs.map((run) => run.text).join("") === stored) {
      for (const run of runs) {
        const part = document.createElement("span");
        part.textContent = run.text;
        for (const [property, item] of Object.entries(run.style))
          part.style[property] = property === "fontSize" ? scaledFontSize(item) : item;
        content.append(part);
      }
    } else content.append(document.createTextNode(shown));
    if (formatting?.rotation) {
      content.style.width = "max-content";
      content.style.whiteSpace = "nowrap";
      content.style.justifySelf = "center";
      content.style.alignSelf = "center";
      content.style.transform = `rotate(${formatting.rotation}deg)`;
      content.style.transformOrigin = "center";
    }
    if (formatting?.shrinkToFit && !formatting?.rotation && !showingFormula)
      element.classList.add("shrink-fit");
    element.append(content);
    const sparkline = state.sparklinesBySheet[state.activeIndex]?.get(address);
    if (sparkline) {
      element.classList.add("has-sparkline");
      element.append(sparklineGraphic(sparkline));
    }
    const link = typeof cell?.l?.Target === "string" ? cell.l.Target : "";
    if (link) {
      element.classList.add("has-link");
      element.dataset.link = link;
      if (!element.style.color) element.style.color = "#0563c1";
      if (!element.style.textDecoration) {
        element.style.textDecoration = "underline";
        element.style.textUnderlineOffset = "2px";
      }
    }
    const note = noteInfo(address);
    if (note.parts.length) {
      element.classList.add("has-comment");
      if (note.threaded) element.classList.add("has-thread");
      const mark = document.createElement("span");
      mark.className = "cell-comment-mark";
      mark.setAttribute("aria-hidden", "true");
      element.append(mark);
    }
    element.title = shown || link;
    return element;
  }

  // Long text goes on over the empty cells to its right, as in Excel.
  function letTextSpill(element, r, c, covered) {
    const { textAlign, whiteSpace } = element.style;
    if (["is-number", "shows-formula", "shrink-fit"].some((name) => element.classList.contains(name)) ||
        !["", "left"].includes(textAlign) || whiteSpace === "pre-wrap" || covered.has(`${r}:${c}`)) return;
    const content = element.querySelector(".cell-content");
    if (!content.textContent || content.style.transform) return;
    // Frozen columns stay in place, so the text must not cross their edge.
    const freezeEnd = state.freeze.colStart + state.freeze.cols;
    const last = c < freezeEnd ? freezeEnd : state.colCount;
    let room = 0;
    for (let next = c + 1; next < last && room < MAX_SPILL; next++) {
      if (covered.has(`${r}:${next}`) || displayText(cellByPosition(r, next), activeSheetName(), r, next)) break;
      room += state.columnWidths[next];
    }
    if (!room) return;
    element.classList.add("spills");
    content.style.maxWidth = `calc(100% + ${room}px)`;
  }

  function buildGridRow(r, top, matchSet, bounds, covered) {
    const row = document.createElement("div");
    row.className = "grid-row";
    for (const name of concealmentMarks(r, state.rowConcealed)) row.classList.add(name);
    row.dataset.row = String(r);
    row.style.top = `${top}px`;
    row.style.setProperty("--row-height", `${state.rowHeights[r]}px`);
    // A low row needs its space for the text.
    const spare = (state.rowHeights[r] / state.zoom - 20) / 2;
    if (spare < (state.compactGrid ? 2 : 6)) row.style.setProperty("--cell-vertical-padding", `${Math.max(0, spare)}px`);
    row.style.width = `${gridWidth()}px`;
    const number = document.createElement("div");
    number.className = "grid-row-number";
    number.textContent = String(r + 1);
    number.title = t("select.row", { name: String(r + 1) });
    number.setAttribute("aria-label", t("select.row", { name: String(r + 1) }));
    appendOutlineToggle(number, "row", r);
    if ((state.selectionScope === "rows" || state.selectionScope === "all") &&
        r >= bounds.firstRow && r <= bounds.lastRow)
      number.classList.add("selected");
    number.addEventListener("pointerdown", (event) => {
      if (event.button !== 0 || event.target !== number) return;
      event.preventDefault();
      event.stopPropagation();
      selectRow(r);
      headerSelectionDrag = {
        kind: "rows",
        anchor: r,
        pointerId: event.pointerId,
      };
    });
    const handle = document.createElement("div");
    handle.className = "row-resize-handle";
    handle.title = t("resize.row", { name: String(r + 1) });
    handle.addEventListener("pointerdown", (event) => startRowResize(event, r));
    handle.addEventListener("dblclick", (event) => {
      event.preventDefault();
      event.stopPropagation();
      finishPointerInteraction();
      autoFitRow(r);
    });
    number.append(handle);
    row.append(number);
    appendVisibleColumns(row, (c, frozen, edge) => {
      const element = createGridCell(r, c, matchSet, bounds);
      if (covered.has(`${r}:${c}`)) element.classList.add("merge-covered");
      letTextSpill(element, r, c, covered);
      if (frozen) {
        element.classList.add("frozen-col");
        element.style.left = `${state.columnOffsets[c]}px`;
        if (edge) element.classList.add("frozen-edge");
      }
      return element;
    });
    return row;
  }

  function coverMerges(merges, rowStart, rowEnd) {
    const covered = new Set();
    const columns = columnWindow();
    const mark = (r, c1, c2) => {
      for (let c = c1; c <= c2; c++) {
        if (state.columnWidths[c] === 0) continue;
        covered.add(`${r}:${c}`);
      }
    };
    for (const merge of merges) {
      if (merge.e.r < rowStart || merge.s.r >= rowEnd || merge.s.c >= state.colCount) continue;
      const end = Math.min(state.colCount - 1, merge.e.c);
      for (let r = Math.max(rowStart, merge.s.r); r <= Math.min(rowEnd - 1, merge.e.r); r++) {
        if (state.rowHeights[r] === 0) continue;
        if (columns.frozenEnd > state.freeze.colStart) {
          const c1 = Math.max(merge.s.c, state.freeze.colStart);
          const c2 = Math.min(end, columns.frozenEnd - 1);
          if (c1 <= c2) mark(r, c1, c2);
        }
        const c1 = Math.max(merge.s.c, columns.first);
        const c2 = Math.min(end, columns.last - 1);
        if (c1 <= c2) mark(r, c1, c2);
      }
    }
    return covered;
  }

  function appendMergeSlice(parent, merge, matchSet, bounds, r1, r2, c1, c2, topOrigin, pinX, showValue) {
    const left = state.columnOffsets[c1];
    const right = state.columnOffsets[Math.min(c2 + 1, state.colCount)] ?? left;
    const top = state.rowOffsets[r1] - topOrigin;
    const bottom = state.rowOffsets[Math.min(r2 + 1, state.rowCount)] - topOrigin;
    if (!(right > left) || !(bottom > top)) return;
    const overlay = createGridCell(merge.s.r, merge.s.c, matchSet, bounds);
    // A merge that crosses a frozen column is drawn as separate slices.
    // Only the left slice keeps the value, so the text is not repeated.
    if (!showValue) overlay.querySelector(".cell-content").replaceChildren();
    overlay.classList.add("grid-merge");
    overlay.style.left = `${left}px`;
    overlay.style.top = `${top}px`;
    overlay.style.width = `${right - left}px`;
    overlay.style.height = `${bottom - top}px`;
    if (pinX) {
      overlay.classList.add("frozen-col");
      overlay.dataset.left = String(left);
    }
    parent.append(overlay);
  }

  function renderMergeRange(parent, merges, matchSet, bounds, rowStart, rowEnd, topOrigin, clipRows) {
    const colEnd = state.freeze.colStart + state.freeze.cols;
    const columns = columnWindow();
    for (const merge of merges) {
      if (merge.e.r < rowStart || merge.s.r >= rowEnd || merge.s.c >= state.colCount) continue;
      const r1 = clipRows ? Math.max(merge.s.r, rowStart) : merge.s.r;
      const r2 = clipRows ? Math.min(merge.e.r, rowEnd - 1) : merge.e.r;
      const slices = [];
      if (state.freeze.cols && merge.e.c >= state.freeze.colStart && merge.s.c < colEnd) {
        slices.push({
          pin: true,
          c1: Math.max(merge.s.c, state.freeze.colStart),
          c2: Math.min(merge.e.c, colEnd - 1),
        });
      }
      const bodyCol = state.freeze.cols ? Math.max(merge.s.c, colEnd) : merge.s.c;
      const bodyStart = Math.max(bodyCol, columns.first);
      const bodyEnd = Math.min(merge.e.c, columns.last - 1, state.colCount - 1);
      if (bodyStart <= bodyEnd)
        slices.push({ pin: false, c1: bodyStart, c2: bodyEnd });
      slices.forEach((slice, index) => {
        const originHere = merge.s.c >= slice.c1 && merge.s.c <= slice.c2;
        // A frozen slice keeps the value. A body slice keeps it only while the
        // origin column is mounted, so the text does not jump onto the tail.
        appendMergeSlice(
          parent, merge, matchSet, bounds, r1, r2, slice.c1, slice.c2, topOrigin,
          slice.pin, slice.pin ? index === 0 : originHere,
        );
      });
    }
  }

  const EMU_PER_PIXEL = 9525;

  function objectBox(item) {
    const originColumn = Math.min(item.col, state.colCount);
    const originRow = Math.min(item.row, state.rowCount);
    // XLS files give a place inside a cell as a part of its size, and other files as a distance.
    const across = (col, part) => {
      const start = state.columnOffsets[col] ?? gridWidth();
      return start + (part ? part * ((state.columnOffsets[col + 1] ?? gridWidth()) - start) : 0);
    };
    const down = (row, part) => {
      const start = state.rowOffsets[row] ?? gridHeight();
      return start + (part ? part * ((state.rowOffsets[row + 1] ?? gridHeight()) - start) : 0);
    };
    const pixels = (length) => ((length || 0) / EMU_PER_PIXEL) * state.zoom;
    const left = across(originColumn, item.colPart) + pixels(item.colOff);
    const top = down(originRow, item.rowPart) + pixels(item.rowOff);
    let right;
    let bottom;
    if (Number.isFinite(item.toCol) && Number.isFinite(item.toRow)) {
      const endColumn = Math.max(originColumn, Math.min(state.colCount, item.toCol));
      const endRow = Math.max(originRow, Math.min(state.rowCount, item.toRow));
      right = across(endColumn, item.toColPart) + pixels(item.toColOff);
      bottom = down(endRow, item.toRowPart) + pixels(item.toRowOff);
    } else if (item.extCx || item.extCy) {
      right = left + pixels(Math.max(item.extCx || 0, item.type === "shape" ? 0 : 24 * EMU_PER_PIXEL));
      bottom = top + pixels(Math.max(item.extCy || 0, item.type === "shape" ? 0 : 18 * EMU_PER_PIXEL));
    } else {
      right = left + 180;
      bottom = top + 100;
    }
    // Lines may have no height, and small shapes are drawn as small as they are.
    const [wide, high] = item.type === "shape" ? [2, 2] : [24, 18];
    let box = { left, top, width: Math.max(wide, right - left), height: Math.max(high, bottom - top) };
    if (item.inner) {
      const { x, y, w, h } = item.inner;
      const least = item.type === "shape" ? 2 : 8;
      box = { left: left + x * box.width, top: top + y * box.height, width: Math.max(least, w * box.width), height: Math.max(least, h * box.height) };
    }
    if (item.covers && item.turn % 180 >= 45 && item.turn % 180 < 135) {
      // The place of something on its side is the place that it covers after it is turned.
      const { width, height } = box;
      box = { left: left + (width - height) / 2, top: top + (height - width) / 2, width: height, height: width };
    }
    return box;
  }

  /** Shows only the part of a picture that the file keeps, by moving the rest out of its box. */
  function cropPicture(picture, { left, right, top, bottom }) {
    const [wide, high] = [1 - left - right, 1 - top - bottom];
    if (wide < 0.02 || high < 0.02) return;
    Object.assign(picture.style, {
      position: "absolute", maxWidth: "none", objectFit: "fill", width: `${100 / wide}%`, height: `${100 / high}%`,
      left: `${(-left / wide) * 100}%`, top: `${(-top / high) * 100}%`,
    });
  }

  /** Whether text in this color would be lost on white, as the background of a shape is not drawn. */
  function isPale(color) {
    const [red, green, blue] = [1, 3, 5].map((at) => parseInt(color.slice(at, at + 2), 16));
    return red * 0.299 + green * 0.587 + blue * 0.114 > 200;
  }

  function appendTextRuns(node, item, onDark = false) {
    const runs = item.runs?.filter((run) => run.text) || [];
    if (!runs.length) {
      node.append(document.createTextNode(item.text || ""));
      return;
    }
    for (const run of runs) {
      const span = document.createElement("span");
      span.textContent = run.text;
      if (run.size) span.style.fontSize = `${run.size}pt`;
      if (run.color && (onDark || !isPale(run.color))) span.style.color = run.color;
      if (run.bold) span.style.fontWeight = "700";
      if (run.italic) span.style.fontStyle = "italic";
      if (run.family) span.style.fontFamily = `"${run.family.replace(/["\\]/g, "")}", ${getComputedStyle(document.body).fontFamily}`;
      if (run.stroke) span.style.webkitTextStroke = `${run.stroke.width}px ${run.stroke.color}`;
      const effects = window.ShapeEffects.css(run);
      if (effects) Object.assign(span.style, { filter: effects, display: "inline-block", whiteSpace: "pre-wrap" });
      if (run.gradient?.stops.length > 1) {
        const stops = run.gradient.stops.map((stop) => `${stop.color} ${Math.round(stop.at * 100)}%`).join(", ");
        Object.assign(span.style, { backgroundImage: `linear-gradient(${Math.round((run.gradient.angle || 0) + 90)}deg, ${stops})`, backgroundClip: "text", color: "transparent" });
      }
      node.append(span);
    }
  }

  function chartGraphic(chartData) {
    const graphic = document.createElement("div");
    graphic.className = "chart-graphic";
    const markup = window.CellObjects.chartSvg?.(chartData) || "";
    if (markup) graphic.innerHTML = markup;
    return graphic;
  }

  /** The words of a WordArt shape in its form, or null where the form is not known. */
  function bentWords(item, box, text) {
    const { number, old, path, ...bend } = item.bend;
    const [top, right, bottom, left] = ["Top", "Right", "Bottom", "Left"].map((side) => parseFloat(text.style[`padding${side}`]) || 0);
    const [w, h] = [box.width - left - right, box.height - top - bottom];
    if (number) Object.assign(bend, window.WordArt.oldForm(number, old));
    if (path) bend.edges = window.ShapeView.outlines({ path }, w, h);
    const image = window.WordArt.draw({ ...item, bend }, w, h);
    if (!image) return null;
    const words = document.createElement("div");
    words.className = "grid-object-form";
    Object.assign(words.style, { left: `${left}px`, top: `${top}px`, width: `${w}px`, height: `${h}px` });
    words.append(image);
    return words;
  }

  // Drawings are placed for the whole sheet once and rebuilt only when the
  // layout changes, not on every scroll.
  function renderGridObjects() {
    let host = elements.gridInner.querySelector(":scope > .grid-objects");
    if (!host) {
      host = document.createElement("div");
      host.className = "grid-objects";
      elements.gridInner.append(host);
    }
    // The objects are drawn in their own size, and the zoom of the grid scales them as a whole.
    host.style.zoom = String(state.zoom);
    host.style.top = `${-scrollShift / state.zoom}px`;
    if (host.dataset.layout === String(state.layoutVersion)) return;
    host.dataset.layout = String(state.layoutVersion);
    host.replaceChildren();
    const objects = state.objectsBySheet[state.activeIndex];
    if (!objects) return;
    for (const item of objects.stacked || objects.items) {
      if (item.row >= state.rowCount || item.col >= state.colCount) continue;
      const box = Object.fromEntries(Object.entries(objectBox(item)).map(([side, length]) => [side, length / state.zoom]));
      const node = document.createElement("div");
      node.className = `grid-object grid-object-${item.type === "image" ? "image" : item.type}`;
      node.style.left = `${box.left}px`;
      node.style.top = `${box.top}px`;
      node.style.width = `${box.width}px`;
      node.style.height = `${box.height}px`;
      if (item.turn) node.style.transform = `rotate(${item.turn}deg)`;
      if (item.shape) {
        node.classList.add("grid-object-shaped");
        node.innerHTML = window.ShapeView.svg(item.shape, box.width, box.height);
      }
      const effects = item.type === "image" && window.ShapeEffects.css(item);
      if (effects) {
        node.style.filter = effects;
        node.style.overflow = "visible";
      }
      if (item.type === "image" && item.url) {
        const picture = document.createElement("img");
        picture.src = item.url;
        picture.alt = item.name || t("image.alt");
        if (item.crop) cropPicture(picture, item.crop);
        node.append(picture);
      } else if (item.type === "text") {
        const text = document.createElement("div");
        text.className = `grid-object-words${item.middle ? " is-middle" : ""}${item.center ? " is-center" : ""}`;
        if (item.shape) {
          const room = window.ShapeView.textRoom(item.shape, box.width, box.height);
          const sides = [4 + room.top, 6 + room.right, 4 + room.bottom, 6 + room.left];
          // In a flat shape the words need the room more than the space around them does.
          const share = Math.min(1, Math.max(0, box.height - 16) / (sides[0] + sides[2]));
          text.style.padding = sides.map((side, index) => `${Math.round(index % 2 ? side : side * share)}px`).join(" ");
        }
        const words = document.createElement("div");
        appendTextRuns(words, item, Boolean(item.shape && (item.shape.picture || item.shape.pattern || (item.shape.fill && !isPale(item.shape.fill)))));
        text.append(words);
        const bent = item.bend && bentWords(item, box, text);
        if (bent) node.classList.add("grid-object-shaped");
        node.append(bent || text);
        // Words on a shape that is seen from the side lie on its front.
        const transform = item.shape?.view && window.ShapeDepth.transformOf(item.shape, box.width, box.height);
        if (transform) node.lastChild.style.transform = transform;
        if (item.shape?.view && window.ShapeDepth.frameOf(item.shape, box.width, box.height).back[2] > 0 && item.shape.depth) node.lastChild.hidden = true;
      } else if (item.type === "shape") {
        // Nothing but the drawing.
      } else if (item.chartData) {
        node.classList.add("grid-object-chart-drawn");
        node.append(chartGraphic(item.chartData));
      } else node.textContent = item.name || t("chart");
      host.append(node);
    }
  }

  function bodyRowKey() {
    const columns = columnWindow();
    return `${state.rowRenderKey}:${columns.first}:${columns.last}:${columns.frozenEnd}`;
  }

  function paintSearchHits(row, r, matchSet) {
    for (const cell of row.querySelectorAll(".grid-cell")) {
      const c = Number(cell.dataset.col);
      cell.classList.toggle("search-hit", matchSet.has(`${columnName(c)}${r + 1}`));
    }
  }

  let matchCache = { matches: null, sheet: -1, addresses: new Set() };

  function activeMatchSet() {
    if (matchCache.matches !== state.matches || matchCache.sheet !== state.activeIndex) {
      const addresses = new Set();
      for (const entry of state.matches)
        if (entry.sheet === state.activeIndex) addresses.add(entry.address);
      matchCache = { matches: state.matches, sheet: state.activeIndex, addresses };
    }
    return matchCache.addresses;
  }

  function renderRows() {
    renderColumnHeader();
    elements.gridInner
      .querySelectorAll(":scope > .freeze-strip, :scope > .grid-merge")
      .forEach((row) => row.remove());
    const viewport = elements.gridViewport;
    const first = Math.max(0, rowAtOffset(contentTop()) - 8);
    const last = Math.min(
      state.rowCount,
      rowAtOffset(contentTop() + viewport.clientHeight) + 9,
    );
    const matchSet = activeMatchSet();
    const bounds = selectionBounds();
    const merges = state.sheet["!merges"] || [];
    const fragment = document.createDocumentFragment();
    const freezeEnd = state.freeze.rowStart + state.freeze.rows;
    if (state.freeze.rows) {
      const strip = document.createElement("div");
      strip.className = "freeze-strip";
      const covered = coverMerges(merges, state.freeze.rowStart, freezeEnd);
      let offset = 0;
      for (let r = state.freeze.rowStart; r < freezeEnd; r++) {
        if (state.rowHeights[r] === 0) continue;
        strip.append(buildGridRow(r, offset, matchSet, bounds, covered));
        offset += state.rowHeights[r];
      }
      strip.style.top = `${state.rowOffsets[state.freeze.rowStart]}px`;
      strip.style.height = `${offset}px`;
      strip.style.width = `${gridWidth()}px`;
      renderMergeRange(
        strip, merges, matchSet, bounds, state.freeze.rowStart, freezeEnd,
        state.rowOffsets[state.freeze.rowStart], true,
      );
      fragment.append(strip);
    }
    const covered = coverMerges(merges, first, last);
    const key = bodyRowKey();
    const wanted = [];
    for (let r = first; r < last; r++) {
      if (state.rowHeights[r] === 0 || isFrozenRow(r)) continue;
      wanted.push(r);
    }
    const existing = new Map();
    for (const row of elements.gridInner.querySelectorAll(":scope > .grid-row"))
      existing.set(Number(row.dataset.row), row);
    const wantedRows = new Set(wanted);
    for (const [r, row] of existing)
      if (!wantedRows.has(r)) row.remove();
    for (const r of wanted) {
      const row = existing.get(r);
      if (row && row.dataset.key === key) {
        row.style.top = `${state.rowOffsets[r] - scrollShift}px`;
        paintSearchHits(row, r, matchSet);
        continue;
      }
      row?.remove();
      const built = buildGridRow(r, state.rowOffsets[r] - scrollShift, matchSet, bounds, covered);
      built.dataset.key = key;
      fragment.append(built);
    }
    elements.gridInner.append(fragment);
    const mergeHost = document.createDocumentFragment();
    renderMergeRange(mergeHost, merges.filter((merge) =>
      !(state.freeze.rows && merge.s.r >= state.freeze.rowStart && merge.e.r < freezeEnd) &&
      merge.e.r >= first && merge.s.r < last), matchSet, bounds, first, last, scrollShift, false);
    elements.gridInner.append(mergeHost);
    renderGridObjects();
    positionFreezeStrip();
    positionFrozenMerges();
    for (const element of elements.gridInner.querySelectorAll(".shrink-fit:not(.merge-covered)")) {
      const content = element.querySelector(".cell-content");
      const computed = getComputedStyle(element);
      const available = element.clientWidth - parseFloat(computed.paddingLeft) -
        parseFloat(computed.paddingRight);
      if (content.style.transform || content.scrollWidth <= available || available <= 0) continue;
      const ratio = Math.max(0.2, available / content.scrollWidth);
      const align = computed.textAlign;
      content.style.justifySelf = align === "right" ? "end" : align === "center" ? "center" : "start";
      content.style.transformOrigin = align === "right" ? "right center" :
        align === "center" ? "center" : "left center";
      content.style.transform = `scaleX(${ratio})`;
    }
    // The first paint can run before the viewport has a width.
    if (!viewport.clientWidth) {
      requestAnimationFrame(() => {
        if (state.sheet && elements.gridViewport.clientWidth) scheduleRender();
      });
    }
  }

  function scheduleRender() {
    if (state.renderPending) return;
    state.renderPending = true;
    requestAnimationFrame(() => {
      state.renderPending = false;
      if (state.sheet) renderRows();
    });
  }

  function formatStatNumber(value) {
    const locale = window.SheetviewI18n.locale();
    const abs = Math.abs(value);
    if (abs !== 0 && (abs >= 1e15 || abs < 1e-6)) {
      return value.toLocaleString(locale, {
        maximumSignificantDigits: 6,
        notation: "scientific",
      });
    }
    return value.toLocaleString(locale, { maximumFractionDigits: 6 });
  }

  let statsTimer = 0;

  function updateSelectionStats() {
    clearTimeout(statsTimer);
    const container = $("selectionStats");
    const bounds = selectionBounds();
    const span = (bounds.lastRow - bounds.firstRow + 1) *
      (bounds.lastCol - bounds.firstCol + 1);
    if (!state.sheet || span <= 1) {
      container.replaceChildren();
      container.classList.add("hidden");
      container.title = "";
      return;
    }
    const cost = state.sheet["!text"] ? span : state.statCells.length;
    if (cost > IMMEDIATE_STAT_CELLS) statsTimer = setTimeout(showSelectionStats, 120);
    else showSelectionStats();
  }

  function showSelectionStats() {
    const container = $("selectionStats");
    const bounds = selectionBounds();
    let count = 0;
    let numeric = 0;
    let sum = 0;
    let min = Infinity;
    let max = -Infinity;
    const addNumber = (number) => {
      numeric++;
      sum += number;
      if (number < min) min = number;
      if (number > max) max = number;
    };
    const text = state.sheet["!text"];
    if (text) {
      for (let r = bounds.firstRow; r <= bounds.lastRow; r++) {
        const row = text.rows[r];
        if (!row) continue;
        const last = Math.min(bounds.lastCol, row.length - 1);
        for (let c = bounds.firstCol; c <= last; c++) {
          if (!row[c]) continue;
          count++;
          const number = window.CsvText.numericText(row[c]);
          if (number != null) addNumber(number);
        }
      }
    } else {
      for (const entry of state.statCells) {
        if (entry.r < bounds.firstRow || entry.r > bounds.lastRow ||
            entry.c < bounds.firstCol || entry.c > bounds.lastCol) continue;
        count++;
        if (entry.number != null) addNumber(entry.number);
      }
    }
    const items = [];
    if (numeric) items.push([t("stat.average"), formatStatNumber(sum / numeric)]);
    items.push([t("stat.count"), count.toLocaleString(window.SheetviewI18n.locale())]);
    if (numeric) items.push([t("stat.sum"), formatStatNumber(sum)]);
    container.classList.remove("hidden");
    container.replaceChildren();
    for (const [label, value] of items) {
      const item = document.createElement("span");
      const name = document.createElement("span");
      name.textContent = label;
      const number = document.createElement("b");
      number.textContent = value;
      item.append(name, " ", number);
      container.append(item);
    }
    if (numeric) {
      items.push([t("stat.min"), formatStatNumber(min)]);
      items.push([t("stat.max"), formatStatNumber(max)]);
    }
    container.title = items.map(([label, value]) => `${label} ${value}`).join(", ");
  }

  function commentParts(cell, address) {
    const thread = address ? state.threads?.get(address) : null;
    if (thread?.length) return thread;
    if (!Array.isArray(cell?.c)) return [];
    return cell.c.flatMap((note) => {
      const text = String(note?.t ?? "").trim();
      if (!text) return [];
      return [{ author: String(note?.a ?? "").trim(), text }];
    });
  }

  function noteInfo(address) {
    const parts = commentParts(state.sheet?.[address], address);
    return { parts, threaded: Boolean(state.threads?.get(address)?.length) };
  }

  function hideCellNote(force = false) {
    if (notePinned && !force) return;
    notePinned = false;
    $("cellNote").classList.add("hidden");
  }

  function showCellNote(anchor, pin, address) {
    const resolved = address || `${columnName(Number(anchor.dataset.col))}${Number(anchor.dataset.row) + 1}`;
    const { parts } = noteInfo(resolved);
    const note = $("cellNote");
    if (!parts.length) {
      hideCellNote(true);
      return;
    }
    notePinned = pin;
    note.replaceChildren();
    for (const part of parts) {
      const block = document.createElement("p");
      if (part.reply) block.classList.add("comment-reply");
      const label = [part.author, part.when, part.resolved ? t("resolved") : ""].filter(Boolean).join(" · ");
      if (label) {
        const author = document.createElement("strong");
        author.textContent = label;
        block.append(author);
      }
      block.append(document.createTextNode(label ? `\n${part.text}` : part.text));
      note.append(block);
    }
    note.classList.remove("hidden");
    const rect = anchor.getBoundingClientRect();
    const width = note.offsetWidth;
    const height = note.offsetHeight;
    let left = rect.right + 8;
    let top = rect.top;
    if (left + width > window.innerWidth - 8) left = Math.max(8, rect.left - width - 8);
    if (top + height > window.innerHeight - 8) top = Math.max(8, window.innerHeight - height - 8);
    note.style.left = `${left}px`;
    note.style.top = `${top}px`;
  }

  function safeExternalUrl(target) {
    let url;
    try {
      url = new URL(target);
    } catch {
      return "";
    }
    if (!["http:", "https:", "mailto:"].includes(url.protocol) || url.href.length > 2048)
      return "";
    return url.href;
  }

  async function followLink(target) {
    if (!target) return;
    if (target.startsWith("#")) {
      goToReference(target.slice(1));
      return;
    }
    const href = safeExternalUrl(target);
    if (!href) {
      showToast(t("link.onlyWeb"), true);
      return;
    }
    const invoke = tauriInvoke;
    if (invoke) {
      try {
        await invoke("open_link", { url: href });
      } catch (error) {
        console.error("Failed to open link:", error);
        showToast(t("link.fail"), true);
      }
      return;
    }
    window.open(href, "_blank", "noopener,noreferrer");
  }

  function definedNameRef(name) {
    const names = state.workbook?.Workbook?.Names || [];
    const match = names.find((item) =>
      item?.Name && item.Ref && item.Name.toLocaleLowerCase() === name.toLocaleLowerCase());
    return match ? String(match.Ref) : "";
  }

  function resolveLocation(raw) {
    let text = raw.trim();
    if (!text) return { error: "empty" };
    if (!text.includes("!") && !parseAddress(text)) {
      const named = definedNameRef(text);
      if (!named) return { error: "invalid" };
      text = named;
    }
    const parts = splitSheetAddress(text);
    if (!parts) return { error: "invalid" };
    const range = parseAddress(parts.ref);
    if (!range) return { error: "invalid" };
    let sheetIndex = state.activeIndex;
    if (parts.sheetName) {
      const wanted = parts.sheetName.toLocaleLowerCase();
      sheetIndex = state.workbook.SheetNames.findIndex((name) =>
        name.toLocaleLowerCase() === wanted);
      if (sheetIndex < 0) return { error: "sheet" };
    }
    return { sheetIndex, range };
  }

  function sheetLimits(index) {
    if (index === state.activeIndex)
      return { rows: state.rowCount, cols: state.colCount };
    const sheet = state.workbook.Sheets[state.workbook.SheetNames[index]];
    let rows = 0;
    let cols = 0;
    const text = sheet?.["!text"];
    if (text) {
      rows = text.totalRows;
      cols = text.cols;
    } else if (sheet?.["!ref"]) {
      try {
        const range = XLSX.utils.decode_range(sheet["!ref"]);
        rows = range.e.r + 1;
        cols = range.e.c + 1;
      } catch {
        // A bad range falls back to the minimum grid.
      }
    }
    return {
      rows: Math.min(text ? MAX_TEXT_ROWS : MAX_ROWS, Math.max(30, rows)),
      cols: Math.min(MAX_COLS, Math.max(12, cols)),
    };
  }

  function goToReference(raw) {
    const location = resolveLocation(raw);
    const fail = (message) => {
      const error = $("gotoError");
      if ($("gotoDialog").open) error.textContent = message;
      else showToast(message, true);
      return false;
    };
    if (location.error === "empty") return false;
    if (location.error === "sheet") return fail(t("goto.missingSheet"));
    if (location.error) return fail(t("goto.example"));
    const limits = sheetLimits(location.sheetIndex);
    const { s, e } = location.range;
    if (s.r >= limits.rows || e.r >= limits.rows || s.c >= limits.cols || e.c >= limits.cols)
      return fail(t("goto.outside"));
    if (location.sheetIndex !== state.activeIndex) activateSheet(location.sheetIndex);
    if (s.r === e.r && s.c === e.c) selectCell(s.r, s.c);
    else {
      state.selectionAnchor = { r: s.r, c: s.c };
      state.selected = { r: e.r, c: e.c };
      state.selectionScope = "cells";
      updateSelectionBar();
      syncSelectionClasses();
      scrollCellIntoView(s.r, s.c);
      scheduleRender();
      elements.gridViewport.focus({ preventScroll: true });
    }
    const concealed = concealmentMessage(s.r, s.c);
    if (concealed) showToast(concealed);
    return true;
  }

  function openGoto() {
    if (!state.sheet) return;
    const bounds = selectionBounds();
    const first = `${columnName(bounds.firstCol)}${bounds.firstRow + 1}`;
    const last = `${columnName(bounds.lastCol)}${bounds.lastRow + 1}`;
    $("gotoError").textContent = "";
    $("gotoInput").value = first === last ? first : `${first}:${last}`;
    $("gotoDialog").showModal();
    $("gotoInput").select();
  }

  function updateZoomControls() {
    $("zoomLevel").textContent = `${Math.round(state.zoom * 100)}%`;
    $("zoomOut").disabled = state.zoom === ZOOMS[0];
    $("zoomIn").disabled = state.zoom === ZOOMS.at(-1);
  }

  function setZoom(zoom) {
    const next = ZOOMS.includes(zoom) ? zoom : 1;
    if (!state.sheet || next === state.zoom) {
      state.zoom = next;
      updateZoomControls();
      return;
    }
    state.zoom = next;
    applyFreezeLayout(state.freeze);
    renderGridStructure();
    renderRows();
    updateZoomControls();
    scrollCellIntoView(state.selected.r, state.selected.c);
    elements.gridViewport.focus({ preventScroll: true });
    rememberView();
  }

  function stepZoom(direction) {
    const index = Math.max(0, ZOOMS.indexOf(state.zoom));
    setZoom(ZOOMS[Math.max(0, Math.min(ZOOMS.length - 1, index + direction))]);
  }

  function updateSelectionBar() {
    hideCellNote(true);
    const address = `${columnName(state.selected.c)}${state.selected.r + 1}`;
    const cell = cellByPosition(state.selected.r, state.selected.c);
    const bounds = selectionBounds();
    const first = `${columnName(bounds.firstCol)}${bounds.firstRow + 1}`;
    const last = `${columnName(bounds.lastCol)}${bounds.lastRow + 1}`;
    const selectionAddress = first === last ? first : `${first}:${last}`;
    $("cellAddress").textContent = selectionAddress;
    $("cellAddress").title = selectionAddress;
    $("cellValue").textContent = cell?.f ? `=${cell.f}` : cellText(cell);
    const link = typeof cell?.l?.Target === "string" ? cell.l.Target : "";
    const linkButton = $("cellLink");
    linkButton.classList.toggle("hidden", !link);
    linkButton.dataset.link = link;
    linkButton.textContent = link.startsWith("#") ? t("link.goto") : t("link.open");
    linkButton.title = (typeof cell?.l?.Tooltip === "string" && cell.l.Tooltip) || link;
    const note = noteInfo(address);
    const noteButton = $("cellNoteButton");
    noteButton.classList.toggle("hidden", note.parts.length === 0);
    noteButton.textContent = note.threaded ? t("comment") : t("note");
    noteButton.title = note.threaded ? t("comment.show") : t("note.show");
    const validation = window.CellStyles.validationMessage?.(
      state.validationsBySheet[state.activeIndex],
      state.selected.r,
      state.selected.c,
      window.SheetviewI18n.language(),
    ) || "";
    const validationLabel = $("cellValidation");
    validationLabel.textContent = validation;
    validationLabel.title = validation;
    validationLabel.classList.toggle("hidden", !validation);
    updateSelectionStats();
  }

  function updateLimitNotice() {
    const notice = $("limitNotice");
    const text = state.sheet?.["!text"];
    const rowCap = text ? MAX_TEXT_ROWS : MAX_ROWS;
    const truncated = state.actualRows > rowCap || state.actualCols > MAX_COLS || Boolean(text?.truncatedCols);
    notice.textContent = truncated
      ? t("limit", { rows: countLabel(rowCap, "row"), cols: countLabel(MAX_COLS, "column") })
      : "";
    notice.classList.toggle("hidden", !truncated);
  }

  function updateDimensionText() {
    const { rows, cols } = revealHidden() ? hiddenCounts() : concealedCounts();
    const parts = [];
    if (rows) parts.push(countLabel(rows, "hiddenRow"));
    if (cols) parts.push(countLabel(cols, "hiddenColumn"));
    if (state.viewQuery) {
      let shown = 0;
      const total = Math.min(state.rowCount, state.actualRows);
      for (let r = 0; r < total; r++) if (!state.viewHiddenRows[r]) shown++;
      parts.push(t("filter.shownRows", { rows: countLabel(shown, "row") }));
    }
    const suffix = parts.length ? ` · ${parts.join(", ")}` : "";
    $("dimensionText").textContent =
      `${countLabel(state.actualRows, "row")} × ${countLabel(state.actualCols, "column")}${suffix}`;
  }

  function updateHiddenButton() {
    const button = $("hiddenButton");
    const { rows, cols } = hiddenCounts();
    const shown = revealHidden();
    button.classList.toggle("hidden", rows + cols === 0);
    button.textContent = shown ? t("hidden.hide") : t("hidden.show");
    button.title = shown ? t("hidden.hideTitle") : t("hidden.showTitle");
    button.setAttribute("aria-pressed", String(shown));
  }

  function eachFilterRow(span, visit) {
    const end = Math.min(span.r2, state.rowCount - 1);
    for (let r = Math.max(0, span.r1); r <= end; r++) visit(r);
  }

  function filterHiddenCount() {
    const seen = new Set();
    let count = 0;
    for (const span of state.filterSpans) {
      eachFilterRow(span, (r) => {
        if (seen.has(r) || !state.rowHidden[r]) return;
        seen.add(r);
        count++;
      });
    }
    return count;
  }

  function filterSummary() {
    const parts = [];
    const korean = window.SheetviewI18n.language() === "ko";
    for (const span of state.filterSpans) {
      if (!span.summary) continue;
      let hides = false;
      eachFilterRow(span, (r) => {
        if (state.rowHidden[r]) hides = true;
      });
      if (hides) parts.push((korean && span.summaryKo) || span.summary);
    }
    return parts.join("; ");
  }

  function updateFilterNotice() {
    const notice = $("filterNotice");
    if (!notice) return;
    const count = filterHiddenCount();
    notice.classList.toggle("hidden", count === 0);
    if (!count) {
      notice.textContent = "";
      return;
    }
    const rows = countLabel(count, "row");
    const summary = filterSummary();
    const lead = summary ? t("filter.leadNamed", { rows, summary }) : t("filter.lead", { rows });
    const tail = revealHidden() ? t("filter.shown") : t("filter.hidden");
    notice.textContent = lead + tail;
  }

  function pivotSourcePhrase(source) {
    if (!source) return "";
    if (source.kind === "sheet") {
      const place = source.sheet
        ? `${formulaSheetName(source.sheet)}!${source.ref || ""}`.replace(/!$/, "")
        : (source.ref || "");
      return place ? t("pivot.from", { place }) : "";
    }
    if (source.kind === "name" && source.name) return t("pivot.from", { place: source.name });
    if (source.kind === "external") return t("pivot.external");
    if (source.kind === "consolidation") return t("pivot.ranges");
    if (source.kind === "scenario") return t("pivot.scenarios");
    return "";
  }

  function pivotClause(pivot, list) {
    const from = pivotSourcePhrase(pivot.source);
    let core;
    if (list) {
      core = pivot.name || t("pivot.title");
      if (pivot.ref) core = `${core} (${pivot.ref})`;
    } else if (pivot.name && pivot.ref) core = t("pivot.both", { name: pivot.name, ref: pivot.ref });
    else if (pivot.name) core = t("pivot.named", { name: pivot.name });
    else if (pivot.ref) core = t("pivot.place", { ref: pivot.ref });
    else core = t("pivot.plain");
    return from ? `${core} ${from}` : core;
  }

  function joinAnd(items) {
    if (items.length <= 1) return items[0] || "";
    if (items.length === 2) return t("join.pair", { a: items[0], b: items[1] });
    return t("join.more", { list: items.slice(0, -1).join(", "), last: items.at(-1) });
  }

  function updatePivotNotice() {
    const notice = $("pivotNotice");
    if (!notice) return;
    const pivots = state.pivots || [];
    notice.classList.toggle("hidden", pivots.length === 0);
    if (!pivots.length) {
      notice.textContent = "";
      return;
    }
    const lead = pivots.length === 1
      ? t("pivot.one", { item: pivotClause(pivots[0], false) })
      : t("pivot.many", {
        count: countLabel(pivots.length, "pivot"),
        items: joinAnd(pivots.map((pivot) => pivotClause(pivot, true))),
      });
    const tail = pivots.length === 1 ? t("pivot.saved.one") : t("pivot.saved.many");
    notice.textContent = lead + tail;
  }

  function toggleRevealHidden() {
    const { rows, cols } = hiddenCounts();
    if (!state.sheet || rows + cols === 0) return;
    state.revealHiddenBySheet[state.activeIndex] = !revealHidden();
    applyHiddenBases();
    applyFreezeLayout(state.freeze);
    renderGridStructure();
    renderRows();
    updateHiddenButton();
    updateFilterNotice();
    updateDimensionText();
    scrollCellIntoView(state.selected.r, state.selected.c);
    elements.gridViewport.focus({ preventScroll: true });
  }

  function updateFormulaButton() {
    const button = $("formulaButton");
    const shown = showFormulas();
    button.title = shown ? t("formulas.hide") : t("formulas.show");
    button.setAttribute("aria-pressed", String(shown));
  }

  function toggleShowFormulas() {
    if (!state.sheet) return;
    const next = !showFormulas();
    state.showFormulasBySheet[state.activeIndex] = next;
    state.rowRenderKey++;
    updateFormulaButton();
    rebuildStats();
    if (state.viewQuery) refreshViewFilter();
    updateSelectionStats();
    if (state.query) runSearch();
    else renderRows();
    if (next && !state.cellKeys.some((key) => formulaText(state.sheet[key])))
      showToast(t("formulas.none"));
    elements.gridViewport.focus({ preventScroll: true });
  }

  function updateCalcButton() {
    const button = $("calcButton");
    if (!button) return;
    const on = state.calculate;
    button.textContent = on ? t("calc.saved") : t("calc");
    button.title = on ? t("calc.hide") : t("calc.show");
    button.setAttribute("aria-pressed", String(on));
  }

  let calcRun = 0;
  let calcBusy = false;

  function cancelCalculation() {
    calcRun++;
    calcBusy = false;
  }

  async function toggleCalculate() {
    if (!state.workbook) return;
    if (calcBusy) {
      cancelCalculation();
      updateCalcButton();
      return;
    }
    if (!state.calculate) {
      if (!activeSheetHasFormulas()) {
        showToast(t("calc.none"));
        return;
      }
      ensureCalc();
      const run = ++calcRun;
      calcBusy = true;
      if (!(await warmActiveFormulas(run))) return;
      calcBusy = false;
      state.calculate = true;
      if (state.calc && state.calc.fallbackCount() > 0) showToast(t("calc.partial"));
    } else {
      state.calculate = false;
    }
    clearSearchIndex();
    state.rowRenderKey++;
    updateCalcButton();
    rebuildStats();
    if (state.viewQuery) refreshViewFilter();
    updateSelectionStats();
    if (state.query) runSearch();
    else {
      renderRows();
      updateSelectionBar();
    }
    elements.gridViewport.focus({ preventScroll: true });
  }

  function updateFreezeButton() {
    const button = $("freezeButton");
    const frozen = state.freeze.rows > 0 || state.freeze.cols > 0;
    button.textContent = frozen ? t("unfreeze") : t("freeze");
    button.title = frozen ? t("unfreeze.title") : t("freeze.title");
    button.setAttribute("aria-pressed", String(frozen));
  }

  function toggleFreeze() {
    if (!state.sheet) return;
    if (state.freeze.rows || state.freeze.cols) {
      state.freezeBySheet[state.activeIndex] = null;
      applyFreezeLayout(null);
    } else if (state.selected.r === 0 && state.selected.c === 0) {
      showToast(t("freeze.need"));
      return;
    } else {
      const pane = {
        rows: state.selected.r,
        cols: state.selected.c,
        topRow: state.selected.r,
        topCol: state.selected.c,
      };
      state.freezeBySheet[state.activeIndex] = pane;
      applyFreezeLayout(pane);
    }
    renderGridStructure();
    renderRows();
    updateFreezeButton();
    updateSelectionBar();
    scrollCellIntoView(state.selected.r, state.selected.c);
    elements.gridViewport.focus({ preventScroll: true });
  }

  function syncSelectionClasses() {
    const bounds = selectionBounds();
    const wholeRows = state.selectionScope === "rows" ||
      state.selectionScope === "all";
    const wholeColumns = state.selectionScope === "columns" ||
      state.selectionScope === "all";
    for (const cell of elements.gridInner.querySelectorAll(".grid-cell")) {
      const r = Number(cell.dataset.row);
      const c = Number(cell.dataset.col);
      cell.classList.toggle("selected", inSelection(r, c, bounds));
      cell.classList.toggle(
        "selection-focus",
        r === state.selected.r && c === state.selected.c,
      );
    }
    for (const label of elements.gridInner.querySelectorAll(".grid-column")) {
      const c = Number(label.dataset.col);
      label.classList.toggle(
        "selected",
        wholeColumns && c >= bounds.firstCol && c <= bounds.lastCol,
      );
    }
    for (const row of elements.gridInner.querySelectorAll(".grid-row")) {
      const r = Number(row.dataset.row);
      row.querySelector(".grid-row-number").classList.toggle(
        "selected",
        wholeRows && r >= bounds.firstRow && r <= bounds.lastRow,
      );
    }
    elements.gridInner.querySelector(".grid-corner").classList.toggle(
      "selected",
      state.selectionScope === "all",
    );
  }

  function selectRange(anchor, focus, scope) {
    state.selectionAnchor = anchor;
    state.selected = focus;
    state.selectionScope = scope;
    elements.gridViewport.focus({ preventScroll: true });
    updateSelectionBar();
    syncSelectionClasses();
  }

  function selectColumn(c) {
    selectColumnRange(c, c);
  }

  function selectRow(r) {
    selectRowRange(r, r);
  }

  function selectColumnRange(anchor, focus) {
    selectRange(
      { r: dataRowCount() - 1, c: anchor },
      { r: 0, c: focus },
      "columns",
    );
  }

  function selectRowRange(anchor, focus) {
    selectRange(
      { r: anchor, c: dataColCount() - 1 },
      { r: focus, c: 0 },
      "rows",
    );
  }

  function selectAll() {
    selectRange(
      { r: dataRowCount() - 1, c: dataColCount() - 1 },
      { r: 0, c: 0 },
      "all",
    );
  }

  function mergeForCell(r, c) {
    return (state.sheet?.["!merges"] || []).find((merge) =>
      r >= merge.s.r && r <= merge.e.r && c >= merge.s.c && c <= merge.e.c);
  }

  function selectCell(r, c, scroll = true, extend = false) {
    const merge = mergeForCell(r, c);
    if (merge) ({ r, c } = merge.s);
    state.selected = {
      r: Math.max(0, Math.min(state.rowCount - 1, r)),
      c: Math.max(0, Math.min(state.colCount - 1, c)),
    };
    if (!extend) state.selectionAnchor = { ...state.selected };
    state.selectionScope = "cells";
    updateSelectionBar();
    syncSelectionClasses();
    if (scroll) scrollCellIntoView(state.selected.r, state.selected.c);
    if (scroll) scheduleRender();
  }

  function applyColumnWidth(c, width) {
    state.rowRenderKey++;
    state.layoutVersion++;
    const base = unzoomSize(width, MIN_COL_WIDTH, MAX_COL_WIDTH);
    if (state.naturalColumnWidths.length > c) state.naturalColumnWidths[c] = base;
    state.baseColumnWidths[c] = base;
    state.columnWidths[c] = zoomSize(base);
    rebuildColumnOffsets();
    const totalWidth = `${gridWidth()}px`;
    elements.gridInner.style.width = totalWidth;
    elements.gridInner.querySelector(".grid-header").style.width = totalWidth;
    for (const row of elements.gridInner.querySelectorAll(".grid-row"))
      row.style.width = totalWidth;
    layoutFreezeStrip();
    syncFrozenColumnOffsets();
    const columnWidth = `${state.columnWidths[c]}px`;
    for (const element of elements.gridInner.querySelectorAll(
      `.grid-column[data-col="${c}"], .grid-cell[data-col="${c}"]`,
    ))
      element.style.width = columnWidth;
  }

  function startColumnResize(event) {
    if (event.button !== 0) return;
    event.preventDefault();
    event.stopPropagation();
    const c = Number(event.currentTarget.dataset.col);
    resizeSession = {
      kind: "column",
      index: c,
      start: event.clientX,
      size: state.columnWidths[c],
    };
    document.body.classList.add("resizing-column");
  }

  function autoFitColumn(c) {
    const canvas = document.createElement("canvas");
    const context = canvas.getContext("2d");
    if (!context) return;
    const sampleCell = elements.gridInner.querySelector(".grid-cell");
    context.font = sampleCell ? getComputedStyle(sampleCell).font : "13px sans-serif";
    let width = Math.max(MIN_COL_WIDTH, context.measureText(columnName(c)).width + 24 * state.zoom);
    const pad = (state.compactGrid ? 5 : 21) * state.zoom;
    const measure = (value) => {
      if (!value || width >= MAX_COL_WIDTH) return;
      for (const line of value.replace(/\t/g, " ").split(/\r\n|\r|\n/)) {
        width = Math.max(width, context.measureText(line).width + pad);
        if (width >= MAX_COL_WIDTH) return;
      }
    };
    const textRows = state.sheet["!text"]?.rows;
    if (textRows) {
      const limit = Math.min(textRows.length, state.rowCount);
      for (let r = 0; r < limit; r++) measure(textRows[r]?.[c]);
    } else {
      for (const address of state.cellKeys) {
        const coordinate = XLSX.utils.decode_cell(address);
        if (coordinate.c !== c || coordinate.r >= state.rowCount) continue;
        measure(displayText(state.sheet[address], activeSheetName(), coordinate.r, coordinate.c));
      }
    }
    applyColumnWidth(c, width);
  }

  function applyRowHeight(r, height) {
    const base = unzoomSize(height, MIN_ROW_HEIGHT, MAX_ROW_HEIGHT);
    const next = zoomSize(base);
    const change = next - state.rowHeights[r];
    if (!change) return;
    state.layoutVersion++;
    state.rowHeights[r] = next;
    if (state.naturalRowHeights.length > r) state.naturalRowHeights[r] = base;
    state.baseRowHeights[r] = base;
    for (let i = r + 1; i < state.rowOffsets.length; i++)
      state.rowOffsets[i] += change;
    updateScrollScale();
    for (const row of elements.gridInner.querySelectorAll(".grid-row")) {
      if (row.closest(".freeze-strip")) continue;
      const index = Number(row.dataset.row);
      if (index >= r) row.style.top = `${state.rowOffsets[index] - scrollShift}px`;
      if (index === r) row.style.setProperty("--row-height", `${next}px`);
    }
    layoutFreezeStrip();
  }

  function startRowResize(event, r) {
    if (event.button !== 0) return;
    event.preventDefault();
    event.stopPropagation();
    resizeSession = {
      kind: "row",
      index: r,
      start: event.clientY,
      size: state.rowHeights[r],
      changed: false,
    };
    document.body.classList.add("resizing-row");
  }

  function autoFitRow(r) {
    const probe = document.createElement("div");
    probe.className = "grid-cell row-measure";
    probe.style.setProperty("--grid-zoom", "1");
    probe.style.setProperty("--cell-padding", state.compactGrid ? "2px" : "10px");
    probe.style.setProperty("--cell-vertical-padding", state.compactGrid ? "2px" : "6px");
    document.body.append(probe);
    let height = state.rowHeight;
    for (let c = 0; c < state.colCount; c++) {
      const value = displayText(cellByPosition(r, c), activeSheetName(), r, c);
      if (!value) continue;
      probe.style.width = `${state.baseColumnWidths[c] || state.columnWidths[c]}px`;
      probe.textContent = value;
      height = Math.max(height, Math.ceil(probe.getBoundingClientRect().height));
      if (height >= MAX_ROW_HEIGHT) break;
    }
    probe.remove();
    applyRowHeight(r, height * state.zoom);
    scheduleRender();
  }

  function exportFileName() {
    const base = (state.file?.name || "sheet").replace(/\.[^.]+$/, "") || "sheet";
    const sheetName = state.workbook.SheetNames[state.activeIndex] || "sheet";
    return `${base}-${sheetName}.csv`.replace(/[<>:"/\\|?*\u0000-\u001f]/g, "_");
  }

  async function exportSheet() {
    if (!state.sheet) return;
    const defaultName = exportFileName();
    const invoke = tauriInvoke;
    let started = false;
    try {
      if (invoke) {
        started = await invoke("begin_text_export", { defaultName });
        if (!started) return;
      }
      const chunks = [];
      const parts = window.CsvText.csvChunks({
        rowLimit: Math.min(state.rowCount, Math.max(state.actualRows, 1)),
        colLimit: Math.min(state.colCount, Math.max(state.actualCols, 1)),
        hiddenRow: (r) => state.rowHeights[r] === 0,
        hiddenCol: (c) => state.columnWidths[c] === 0,
        cellAt: sheetCellText,
      });
      for (const chunk of parts) {
        if (invoke) await invoke("write_text_export", { chunk });
        else chunks.push(chunk);
        await yieldToUi();
      }
      if (invoke) {
        await invoke("finish_text_export");
        showToast(t("export.done"));
        return;
      }
      const url = URL.createObjectURL(new Blob(chunks, { type: "text/csv;charset=utf-8" }));
      const link = document.createElement("a");
      link.href = url;
      link.download = defaultName;
      document.body.append(link);
      link.click();
      link.remove();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
      showToast(t("export.done"));
    } catch (error) {
      console.error("Export failed:", error);
      if (invoke && started) {
        try {
          await invoke("cancel_text_export");
        } catch {
          // The unfinished copy is removed on the next export.
        }
      }
      showToast(t("export.fail"), true);
    }
  }

  function printView() {
    if (!state.sheet) return;
    const rowCount = Math.min(state.rowCount, Math.max(state.actualRows, 1));
    const colCount = Math.min(state.colCount, Math.max(state.actualCols, 1));
    const plan = window.PrintPages.plan({
      rowCount,
      colCount,
      hiddenRow: (r) => Boolean(state.viewHiddenRows[r]) || (!revealHidden() && state.rowConcealed[r]),
      hiddenCol: (c) => !revealHidden() && state.colConcealed[c],
    });
    if (!plan.pages.length) {
      showToast(t("print.none"), true);
      return;
    }
    const root = document.createElement("div");
    root.className = "print-root";
    const heading = document.createElement("h1");
    heading.textContent = `${state.file?.name || t("sheet.label")} — ${state.workbook.SheetNames[state.activeIndex]}`;
    root.append(heading);
    for (const page of plan.pages) {
      const section = document.createElement("section");
      section.className = "print-page";
      const table = document.createElement("table");
      const head = document.createElement("tr");
      head.append(document.createElement("th"));
      for (const c of page.cols) {
        const cell = document.createElement("th");
        cell.textContent = columnName(c);
        head.append(cell);
      }
      table.append(head);
      for (const r of page.rows) {
        const row = document.createElement("tr");
        const label = document.createElement("th");
        label.textContent = String(r + 1);
        row.append(label);
        for (const c of page.cols) {
          const cell = document.createElement("td");
          cell.textContent = sheetCellText(r, c);
          row.append(cell);
        }
        table.append(row);
      }
      section.append(table);
      root.append(section);
    }
    if (plan.truncated) {
      const note = document.createElement("p");
      note.textContent = t("print.cap");
      root.append(note);
    }
    document.body.append(root);
    window.print();
    root.remove();
  }

  function copySelection(event) {
    if (!state.sheet) return;
    const bounds = selectionBounds();
    const cellCount =
      (bounds.lastRow - bounds.firstRow + 1) *
      (bounds.lastCol - bounds.firstCol + 1);
    if (cellCount > MAX_COPY_CELLS) {
      event.preventDefault();
      showToast(t("copy.cap"), true);
      return;
    }
    const rows = [];
    for (let r = bounds.firstRow; r <= bounds.lastRow; r++) {
      const values = [];
      for (let c = bounds.firstCol; c <= bounds.lastCol; c++)
        values.push(displayText(cellByPosition(r, c), activeSheetName(), r, c));
      rows.push(values);
    }
    event.clipboardData.setData("text/plain", rowsToTsv(rows));
    event.preventDefault();
    showToast(t("copy.done", { n: countLabel(cellCount, "cell") }), false, 2000);
  }

  function viewportPoint(clientX, clientY) {
    const rect = elements.gridViewport.getBoundingClientRect();
    return {
      x: clientX - rect.left - elements.gridViewport.clientLeft,
      y: clientY - rect.top - elements.gridViewport.clientTop,
    };
  }

  function frozenRowAt(y) {
    const header = state.rowOffsets[0];
    const height = frozenRowHeight();
    if (!height || y < header || y >= header + height) return -1;
    let cursor = header;
    let row = state.freeze.rowStart;
    for (let i = 0; i < state.freeze.rows; i++) {
      const index = state.freeze.rowStart + i;
      if (y < cursor + state.rowHeights[index]) return index;
      cursor += state.rowHeights[index];
      row = index;
    }
    return row;
  }

  function frozenColAt(x) {
    const width = frozenColWidth();
    if (!width || x < ROW_LABEL_WIDTH || x >= ROW_LABEL_WIDTH + width) return -1;
    let cursor = ROW_LABEL_WIDTH;
    let col = state.freeze.colStart;
    for (let i = 0; i < state.freeze.cols; i++) {
      const index = state.freeze.colStart + i;
      if (x < cursor + state.columnWidths[index]) return index;
      cursor += state.columnWidths[index];
      col = index;
    }
    return col;
  }

  function cellAtPoint(clientX, clientY) {
    const viewport = elements.gridViewport;
    const point = viewportPoint(clientX, clientY);
    const header = state.rowOffsets[0];
    if (point.x < ROW_LABEL_WIDTH || point.x >= viewport.clientWidth ||
        point.y < header || point.y >= viewport.clientHeight)
      return null;
    let r = frozenRowAt(point.y);
    if (r < 0) {
      const gridY = contentTop() + point.y;
      if (gridY < header || gridY >= gridHeight()) return null;
      r = rowAtOffset(gridY);
      if (state.rowHeights[r] === 0 || isFrozenRow(r)) return null;
    }
    let c = frozenColAt(point.x);
    if (c < 0) {
      const gridX = viewport.scrollLeft + point.x;
      if (gridX < ROW_LABEL_WIDTH || gridX >= gridWidth()) return null;
      c = 0;
      while (c < state.colCount && gridX >= state.columnOffsets[c + 1]) c++;
      if (c >= state.colCount || state.columnWidths[c] === 0 || isFrozenCol(c)) return null;
    }
    return { r, c };
  }

  function columnAtPoint(clientX) {
    const point = viewportPoint(clientX, 0);
    const frozen = frozenColAt(point.x);
    if (frozen >= 0) return frozen;
    const gridX = elements.gridViewport.scrollLeft + point.x;
    let c = 0;
    while (c < state.colCount - 1 && gridX >= state.columnOffsets[c + 1]) c++;
    while (c < state.colCount - 1 && state.columnWidths[c] === 0) c++;
    return c;
  }

  function rowAtPoint(clientY) {
    const point = viewportPoint(0, clientY);
    const frozen = frozenRowAt(point.y);
    if (frozen >= 0) return frozen;
    const gridY = contentTop() + point.y;
    let r = Math.max(0, Math.min(state.rowCount - 1, rowAtOffset(gridY)));
    while (r < state.rowCount - 1 && state.rowHeights[r] === 0) r++;
    return r;
  }

  function matchLocation(entry) {
    if (state.workbook.SheetNames.length < 2) return entry.address;
    return `${formulaSheetName(state.workbook.SheetNames[entry.sheet])}!${entry.address}`;
  }

  function updateSearchCount() {
    const count = elements.searchCount;
    if (!state.query) {
      count.textContent = "";
      count.title = "";
      return;
    }
    const listed = state.matches.length;
    const truncated = state.searchTruncated;
    const entry = state.matches[state.matchIndex];
    if (!entry) {
      const locale = window.SheetviewI18n.locale();
      count.textContent = truncated
        ? `${listed.toLocaleString(locale)}+`
        : countLabel(listed, "match");
      count.title = truncated ? t("search.more") : "";
      return;
    }
    const location = matchLocation(entry);
    const locale = window.SheetviewI18n.locale();
    const position = truncated
      ? `${(state.matchIndex + 1).toLocaleString(locale)}/${listed.toLocaleString(locale)}+`
      : `${state.matchIndex + 1}/${listed}`;
    count.textContent = state.workbook.SheetNames.length > 1
      ? `${position} ${location}`
      : position;
    count.title = truncated ? t("search.more") : location;
  }

  function indexedText(entry, sheetIndex) {
    const formulaMode = Boolean(state.showFormulasBySheet[sheetIndex] && entry.formula);
    if (state.searchMatchCase) return formulaMode ? entry.formula : entry.value;
    return formulaMode ? entry.formulaFold : entry.valueFold;
  }

  // Results start on the current sheet, then continue through the following sheets.
  function collectMatches(query) {
    const count = state.searchThisSheet ? 1 : state.workbook.SheetNames.length;
    const matches = [];
    state.searchTruncated = false;
    for (let offset = 0; offset < count; offset++) {
      const sheetIndex = state.searchThisSheet
        ? state.activeIndex
        : (state.activeIndex + offset) % state.workbook.SheetNames.length;
      const index = state.searchIndex[sheetIndex];
      // A null entry is a text sheet too large to index. Scan its stored rows.
      if (index === undefined) continue;
      if (index == null) {
        const rows = state.workbook.Sheets[state.workbook.SheetNames[sheetIndex]]?.["!text"]?.rows;
        if (!rows) continue;
        const found = window.CsvText.textMatches(rows, query, {
          matchCase: state.searchMatchCase,
          wholeCell: state.searchWholeCell,
          limit: MAX_ROWS,
        });
        if (found.truncated) state.searchTruncated = true;
        for (const hit of found.matches) {
          matches.push({
            sheet: sheetIndex,
            address: `${columnName(hit.c)}${hit.r + 1}`,
            r: hit.r,
            c: hit.c,
          });
        }
        continue;
      }
      const found = [];
      for (const entry of index) {
        const text = indexedText(entry, sheetIndex);
        if (!text) continue;
        if (state.searchWholeCell ? text !== query : !text.includes(query)) continue;
        found.push({ sheet: sheetIndex, address: entry.address, r: entry.r, c: entry.c });
      }
      found.sort((a, b) => a.r - b.r || a.c - b.c);
      matches.push(...found);
    }
    return matches;
  }

  function readSearchSettings() {
    state.searchMatchCase = $("searchMatchCase").checked;
    state.searchWholeCell = $("searchWholeCell").checked;
    state.searchThisSheet = $("searchThisSheet").checked;
  }

  let searchTimer = 0;
  let searchDirty = false;
  let searchToken = 0;
  let searchRun = null;

  function cancelSearch() {
    clearTimeout(searchTimer);
    searchDirty = false;
    searchToken++;
    searchRun = null;
  }

  function runSearch(options) {
    cancelSearch();
    const run = performSearch(searchToken, options).catch((error) =>
      console.error("Search failed:", error));
    searchRun = run;
    return run;
  }

  async function performSearch(token, { jump = true } = {}) {
    const workbook = state.workbook;
    if (!workbook) return;
    readSearchSettings();
    const raw = elements.search.value.trim();
    const query = state.searchMatchCase ? raw : raw.toLocaleLowerCase();
    if (query) {
      const count = state.searchThisSheet ? 1 : workbook.SheetNames.length;
      const start = state.activeIndex;
      for (let offset = 0; offset < count; offset += 1) {
        const sheetIndex = (start + offset) % workbook.SheetNames.length;
        if (state.searchIndex[sheetIndex] === undefined)
          elements.searchCount.textContent = t("search.working");
        await ensureSearchIndex(sheetIndex);
        // A later keystroke or another file has replaced this search.
        if (token !== searchToken || state.workbook !== workbook) return;
      }
    }
    state.query = query;
    state.matchIndex = -1;
    state.searchTruncated = false;
    state.matches = query ? collectMatches(query) : [];
    updateSearchCount();
    // A partial query must not pull the view onto another sheet. Next, Enter,
    // and F3 open a match that is not on this sheet.
    if (jump && state.matches[0]?.sheet === state.activeIndex) moveMatch(1);
    else scheduleRender();
  }

  function scheduleSearch() {
    cancelSearch();
    searchDirty = true;
    searchTimer = setTimeout(() => runSearch(), 160);
  }

  // Next, Enter, and F3 wait for the text that was just typed.
  async function stepMatch(direction) {
    if (searchDirty) runSearch({ jump: false });
    await searchRun;
    moveMatch(direction);
  }

  function moveMatch(direction) {
    if (!state.matches.length) return;
    state.matchIndex =
      (state.matchIndex + direction + state.matches.length) %
      state.matches.length;
    const target = state.matches[state.matchIndex];
    updateSearchCount();
    if (target.sheet !== state.activeIndex)
      activateSheet(target.sheet, { preserveSearch: true });
    selectCell(target.r, target.c);
    const concealed = concealmentMessage(target.r, target.c);
    if (concealed) showToast(concealed);
  }

  async function openRecent(entry) {
    const invoke = tauriInvoke;
    if (entry?.path && invoke) {
      try {
        const bytes = await invoke("read_recent_file", { path: entry.path });
        const file = new File([new Uint8Array(bytes)], entry.name);
        file.sheetviewPath = entry.path;
        await openFile(file);
        return;
      } catch (error) {
        console.error("Could not reopen a recent file:", error);
        showToast(t("file.recentFail"), true);
      }
    }
    openPicker();
  }

  async function reloadFile() {
    const { sheetviewPath: path, sheetviewPassword } = state.file || {};
    if (!path) return;
    try {
      const bytes = await tauriInvoke("read_recent_file", { path });
      const file = new File([new Uint8Array(bytes)], state.file.name);
      Object.assign(file, { sheetviewPath: path, sheetviewPassword });
      await openFile(file, state.textOptions);
    } catch (error) {
      console.error("Could not reload the file:", error);
      showToast(t("file.reloadFail"), true);
    }
  }

  async function clearRecentFiles() {
    window.SessionStore.clear();
    renderRecentFiles();
    try {
      await tauriInvoke?.("clear_recent_files");
    } catch (error) {
      console.error("Could not clear the recent files:", error);
    }
  }

  async function openPicker() {
    const invoke = tauriInvoke;
    if (invoke) {
      try {
        const picked = await invoke("pick_spreadsheet");
        if (!picked) return;
        const bytes = await invoke("take_picked_file");
        const file = new File([new Uint8Array(bytes)], picked.name);
        file.sheetviewPath = picked.path;
        await openFile(file);
      } catch (error) {
        console.error("Failed to open file:", error);
        showToast(t("file.fail"), true);
      }
      return;
    }
    elements.fileInput.click();
  }
  $("openButton").addEventListener("click", openPicker);
  $("emptyOpenButton").addEventListener("click", openPicker);
  $("newFileButton").addEventListener("click", openPicker);
  $("dropCard").addEventListener("click", openPicker);
  $("reloadButton").addEventListener("click", reloadFile);
  $("recentClear").addEventListener("click", clearRecentFiles);
  for (const id of ["textEncoding", "textDelimiter"]) {
    $(id).addEventListener("change", () => openFile(state.file, {
      encoding: $("textEncoding").value,
      delimiter: $("textDelimiter").value,
    }));
  }
  $("dropCard").addEventListener("keydown", (event) => {
    if (event.key === "Enter" || event.key === " ") {
      event.preventDefault();
      openPicker();
    }
  });
  elements.fileInput.addEventListener("change", (event) => {
    openFile(event.target.files?.[0]);
    event.target.value = "";
  });
  elements.gridViewport.addEventListener("scroll", () => {
    hideCellNote(true);
    followScroll();
    positionFreezeStrip();
    positionFrozenMerges();
    scheduleRender();
  });
  window.addEventListener("resize", () => {
    if (!state.sheet) return;
    const top = contentTop();
    updateScrollScale();
    setContentTop(top);
    scheduleRender();
  });
  elements.gridViewport.addEventListener("wheel", (event) => {
    if (!event.ctrlKey || !state.sheet) return;
    event.preventDefault();
    wheelZoom += event.deltaY;
    if (Math.abs(wheelZoom) < 40) return;
    stepZoom(wheelZoom > 0 ? -1 : 1);
    wheelZoom = 0;
  }, { passive: false });
  elements.gridViewport.addEventListener("pointerover", (event) => {
    if (!(event.target instanceof Element)) return;
    const cell = event.target.closest(".grid-cell.has-comment");
    if (!cell) {
      hideCellNote();
      return;
    }
    showCellNote(cell, false);
  });
  elements.gridViewport.addEventListener("pointerleave", () => hideCellNote());
  elements.gridViewport.addEventListener("pointerdown", (event) => {
    if (!state.sheet || (event.pointerType === "mouse" && event.button !== 0)) return;
    if (!(event.target instanceof Element) || !event.target.closest(".grid-cell"))
      return;
    const linked = event.target.closest(".grid-cell")?.dataset.link;
    if (linked && (event.ctrlKey || event.metaKey) && !event.shiftKey) {
      event.preventDefault();
      followLink(linked);
      return;
    }
    const cell = cellAtPoint(event.clientX, event.clientY);
    if (!cell) return;
    event.preventDefault();
    elements.gridViewport.focus({ preventScroll: true });
    const merged = event.target.closest(".grid-merge");
    selectCell(merged ? Number(merged.dataset.row) : cell.r,
      merged ? Number(merged.dataset.col) : cell.c, false, event.shiftKey);
    selectionDragging = true;
  });
  window.addEventListener("pointermove", (event) => {
    if (resizeSession) {
      // Recover if the release happened outside the window or was not delivered.
      if (event.buttons === 0) {
        finishPointerInteraction();
        return;
      }
      const distance = resizeSession.kind === "column"
        ? event.clientX - resizeSession.start
        : event.clientY - resizeSession.start;
      if (resizeSession.kind === "column")
        applyColumnWidth(resizeSession.index, resizeSession.size + distance);
      else if (Math.abs(distance) >= 3) {
        applyRowHeight(resizeSession.index, resizeSession.size + distance);
        resizeSession.changed = true;
      }
      return;
    }
    if (headerSelectionDrag) {
      if (event.pointerId !== headerSelectionDrag.pointerId) return;
      if (headerSelectionDrag.kind === "columns") {
        const c = columnAtPoint(event.clientX);
        if (c !== state.selected.c)
          selectColumnRange(headerSelectionDrag.anchor, c);
      } else {
        const r = rowAtPoint(event.clientY);
        if (r !== state.selected.r)
          selectRowRange(headerSelectionDrag.anchor, r);
      }
      return;
    }
    if (!selectionDragging) return;
    const cell = cellAtPoint(event.clientX, event.clientY);
    if (cell && (cell.r !== state.selected.r || cell.c !== state.selected.c))
      selectCell(cell.r, cell.c, false, true);
  });
  function finishPointerInteraction() {
    if (resizeSession?.kind === "row" && resizeSession.changed)
      scheduleRender();
    if (resizeSession?.kind === "column") scheduleRender();
    resizeSession = null;
    selectionDragging = false;
    headerSelectionDrag = null;
    document.body.classList.remove("resizing-column");
    document.body.classList.remove("resizing-row");
  }
  window.addEventListener("pointerup", finishPointerInteraction);
  window.addEventListener("pointercancel", finishPointerInteraction);
  window.addEventListener("blur", finishPointerInteraction);
  elements.gridViewport.addEventListener("copy", copySelection);
  function cellFilled(r, c) {
    if (r < 0 || c < 0 || r >= state.rowCount || c >= state.colCount) return false;
    return cellText(cellByPosition(r, c)) !== "";
  }

  function stepVisible(r, c, dr, dc) {
    let nextRow = r + dr;
    let nextCol = c + dc;
    while (nextRow >= 0 && nextRow < state.rowCount &&
           nextCol >= 0 && nextCol < state.colCount &&
           (state.rowHeights[nextRow] === 0 || state.columnWidths[nextCol] === 0)) {
      nextRow += dr;
      nextCol += dc;
    }
    if (nextRow < 0 || nextRow >= state.rowCount ||
        nextCol < 0 || nextCol >= state.colCount) return null;
    return { r: nextRow, c: nextCol };
  }

  // Ctrl+arrow follows the filled block, then the next filled cell, and skips
  // concealed rows and columns.
  function jumpEdge(r, c, dr, dc, filled) {
    const next = stepVisible(r, c, dr, dc);
    if (!next) return { r, c };
    if (filled && cellFilled(next.r, next.c)) {
      let cursor = next;
      while (true) {
        const further = stepVisible(cursor.r, cursor.c, dr, dc);
        if (!further || !cellFilled(further.r, further.c)) return cursor;
        cursor = further;
      }
    }
    if (!cellFilled(next.r, next.c)) {
      let cursor = next;
      while (true) {
        if (cellFilled(cursor.r, cursor.c)) return cursor;
        const further = stepVisible(cursor.r, cursor.c, dr, dc);
        if (!further) return cursor;
        cursor = further;
      }
    }
    return next;
  }

  function jumpFromSelection(dr, dc) {
    const merge = mergeForCell(state.selected.r, state.selected.c);
    const origin = merge ? merge.s : state.selected;
    let r = state.selected.r;
    let c = state.selected.c;
    if (merge) {
      if (dr > 0) r = merge.e.r;
      else if (dr < 0) r = merge.s.r;
      if (dc > 0) c = merge.e.c;
      else if (dc < 0) c = merge.s.c;
    }
    return jumpEdge(r, c, dr, dc, cellFilled(origin.r, origin.c));
  }

  function firstVisibleColumn() {
    let c = 0;
    while (c < state.colCount - 1 && state.columnWidths[c] === 0) c++;
    return c;
  }

  function homeCell() {
    let r = state.freeze.rows ? state.freeze.topRow : 0;
    let c = state.freeze.cols ? state.freeze.topCol : 0;
    while (r < state.rowCount - 1 && state.rowHeights[r] === 0) r++;
    while (c < state.colCount - 1 && state.columnWidths[c] === 0) c++;
    return { r, c };
  }

  function endCell() {
    let r = Math.min(state.rowCount, Math.max(state.actualRows, 1)) - 1;
    let c = Math.min(state.colCount, Math.max(state.actualCols, 1)) - 1;
    while (r > 0 && state.rowHeights[r] === 0) r--;
    while (c > 0 && state.columnWidths[c] === 0) c--;
    return { r, c };
  }

  // Moves one screen up or down and lands on a visible row.
  function pageMove(direction, extend) {
    const page = Math.max(
      state.rowHeight,
      elements.gridViewport.clientHeight - state.rowOffsets[0] - frozenRowHeight(),
    );
    const from = state.selected.r;
    let r = rowAtOffset(state.rowOffsets[from] + direction * page);
    r = Math.max(0, Math.min(state.rowCount - 1, r));
    while (r !== from && state.rowHeights[r] === 0) r -= direction;
    if (r === from) r = stepVisible(from, state.selected.c, direction, 0)?.r ?? from;
    setContentTop(contentTop() + direction * page);
    selectCell(r, state.selected.c, true, extend);
  }

  function stepSheet(direction) {
    const next = state.activeIndex + direction;
    if (next < 0 || next >= state.workbook.SheetNames.length) return;
    activateSheet(next, { preserveSearch: true });
  }

  elements.tabs.addEventListener("keydown", (event) => {
    const last = state.workbook.SheetNames.length - 1;
    const target = {
      ArrowLeft: Math.max(0, state.activeIndex - 1),
      ArrowRight: Math.min(last, state.activeIndex + 1),
      Home: 0,
      End: last,
    }[event.key];
    if (target === undefined) return;
    event.preventDefault();
    if (target !== state.activeIndex) activateSheet(target, { preserveSearch: true });
    elements.tabs.querySelector('[aria-selected="true"]')?.focus();
  });
  elements.gridViewport.addEventListener("keydown", (event) => {
    if (!state.sheet || event.altKey) return;
    if ((event.key === "PageUp" || event.key === "PageDown") && !event.ctrlKey && !event.metaKey) {
      event.preventDefault();
      pageMove(event.key === "PageUp" ? -1 : 1, event.shiftKey);
      return;
    }
    const moves = {
      ArrowUp: [-1, 0],
      ArrowDown: [1, 0],
      ArrowLeft: [0, -1],
      ArrowRight: [0, 1],
    };
    if (moves[event.key]) {
      event.preventDefault();
      const [dr, dc] = moves[event.key];
      if (event.ctrlKey || event.metaKey) {
        const target = jumpFromSelection(dr, dc);
        selectCell(target.r, target.c, true, event.shiftKey);
        return;
      }
      const merge = mergeForCell(state.selected.r, state.selected.c);
      const hiddenRow = (index) => state.rowHeights[index] === 0;
      const hiddenCol = (index) => state.columnWidths[index] === 0;
      const nextRow = merge && dr
        ? moveIndex(dr > 0 ? merge.e.r : merge.s.r, dr, state.rowCount, hiddenRow)
        : moveIndex(state.selected.r, dr, state.rowCount, hiddenRow);
      const nextCol = merge && dc
        ? moveIndex(dc > 0 ? merge.e.c : merge.s.c, dc, state.colCount, hiddenCol)
        : moveIndex(state.selected.c, dc, state.colCount, hiddenCol);
      selectCell(nextRow, nextCol, true, event.shiftKey);
      return;
    }
    if (event.key === "Home") {
      event.preventDefault();
      const target = event.ctrlKey || event.metaKey
        ? homeCell()
        : { r: state.selected.r, c: firstVisibleColumn() };
      selectCell(target.r, target.c, true, event.shiftKey);
      return;
    }
    if (event.key === "End" && (event.ctrlKey || event.metaKey)) {
      event.preventDefault();
      const target = endCell();
      selectCell(target.r, target.c, true, event.shiftKey);
    }
  });
  document.addEventListener("keydown", (event) => {
    if ($("gotoDialog").open || $("passwordDialog").open) return;
    if (event.key === "Escape") hideCellNote(true);
    if (event.altKey) return;
    const command = event.ctrlKey || event.metaKey;
    if (command && !event.shiftKey && event.key.toLowerCase() === "o") {
      event.preventDefault();
      openPicker();
      return;
    }
    if (!state.sheet) return;
    // Refreshing the app window would close the file, so read it again instead.
    if (tauriInvoke && (event.key === "F5" || (command && event.key.toLowerCase() === "r"))) {
      event.preventDefault();
      reloadFile();
      return;
    }
    if (command && (event.key === "PageUp" || event.key === "PageDown")) {
      event.preventDefault();
      stepSheet(event.key === "PageUp" ? -1 : 1);
      return;
    }
    if (event.key === "F3" && !event.ctrlKey && !event.metaKey) {
      event.preventDefault();
      stepMatch(event.shiftKey ? -1 : 1);
      return;
    }
    if (!(event.ctrlKey || event.metaKey)) return;
    const key = event.key.toLowerCase();
    const typing = event.target instanceof Element &&
      event.target.closest("input, textarea, [contenteditable]");
    if (key === "g" && !event.shiftKey) {
      event.preventDefault();
      openGoto();
      return;
    }
    if (!typing && !event.shiftKey &&
        (event.code === "Equal" || event.code === "NumpadAdd")) {
      event.preventDefault();
      stepZoom(1);
      return;
    }
    if (!typing && !event.shiftKey &&
        (event.code === "Minus" || event.code === "NumpadSubtract")) {
      event.preventDefault();
      stepZoom(-1);
      return;
    }
    if (!typing && !event.shiftKey &&
        (event.code === "Digit0" || event.code === "Numpad0")) {
      event.preventDefault();
      setZoom(1);
      return;
    }
    if (key === "p" && !event.shiftKey) {
      event.preventDefault();
      printView();
      return;
    }
    if (key === "f" && !event.shiftKey) {
      event.preventDefault();
      elements.search.focus();
      elements.search.select();
      return;
    }
    if (!typing && !event.shiftKey && event.code === "Backquote") {
      event.preventDefault();
      toggleShowFormulas();
      return;
    }
    if (key !== "a" || event.shiftKey || typing) return;
    event.preventDefault();
    selectAll();
  });
  elements.search.addEventListener("input", scheduleSearch);
  elements.search.addEventListener("keydown", (event) => {
    if (event.key === "Enter") {
      event.preventDefault();
      stepMatch(event.shiftKey ? -1 : 1);
    }
    if (event.key === "Escape") {
      elements.search.value = "";
      runSearch();
    }
  });
  $("searchPrev").addEventListener("click", () => stepMatch(-1));
  $("searchNext").addEventListener("click", () => stepMatch(1));
  $("searchOptionsButton").addEventListener("click", () => {
    const panel = $("searchOptions");
    const open = panel.classList.toggle("hidden");
    $("searchOptionsButton").setAttribute("aria-expanded", String(!open));
  });
  for (const id of ["searchMatchCase", "searchWholeCell", "searchThisSheet"]) {
    $(id).addEventListener("change", () => {
      if (elements.search.value.trim()) runSearch();
    });
  }
  $("exportButton").addEventListener("click", exportSheet);
  $("printButton").addEventListener("click", printView);
  $("freezeButton").addEventListener("click", toggleFreeze);
  $("calcButton").addEventListener("click", toggleCalculate);
  $("formulaButton").addEventListener("click", toggleShowFormulas);
  $("languageButton").addEventListener("click", () => {
    const next = window.SheetviewI18n.language() === "ko" ? "en" : "ko";
    window.SheetviewI18n.setLanguage(next);
    // The web version has every page in both languages. An open file stays open.
    if (window.SheetviewPage?.other && !state.sheet) location.assign(window.SheetviewPage.other);
    else refreshChrome();
  });
  $("hiddenButton").addEventListener("click", toggleRevealHidden);
  $("gotoButton").addEventListener("click", openGoto);
  $("passwordForm").addEventListener("submit", (event) => {
    event.preventDefault();
    closePassword($("passwordInput").value);
  });
  $("passwordCancel").addEventListener("click", () => closePassword(null));
  $("passwordDialog").addEventListener("close", () => {
    // The event comes late, when the dialog may already ask for the next file.
    if (!$("passwordDialog").open) closePassword(null);
  });
  $("gotoCancel").addEventListener("click", () => $("gotoDialog").close());
  $("gotoForm").addEventListener("submit", (event) => {
    event.preventDefault();
    if (goToReference($("gotoInput").value)) $("gotoDialog").close();
  });
  $("gotoInput").addEventListener("input", () => {
    $("gotoError").textContent = "";
  });
  $("zoomOut").addEventListener("click", () => stepZoom(-1));
  $("zoomIn").addEventListener("click", () => stepZoom(1));
  $("zoomLevel").addEventListener("click", () => setZoom(1));
  $("cellLink").addEventListener("click", () => followLink($("cellLink").dataset.link));
  $("cellNoteButton").addEventListener("click", () => {
    const address = `${columnName(state.selected.c)}${state.selected.r + 1}`;
    const cell = elements.gridInner.querySelector(
      `.grid-cell.has-comment[data-row="${state.selected.r}"][data-col="${state.selected.c}"]`,
    );
    showCellNote(cell || $("cellNoteButton"), true, address);
  });

  document.addEventListener("dragenter", (event) => {
    if (!event.dataTransfer?.types.includes("Files")) return;
    event.preventDefault();
    dragDepth++;
    elements.dragOverlay.classList.remove("hidden");
  });
  document.addEventListener("dragover", (event) => {
    if (event.dataTransfer?.types.includes("Files")) event.preventDefault();
  });
  document.addEventListener("dragleave", (event) => {
    if (!event.dataTransfer?.types.includes("Files")) return;
    dragDepth = Math.max(0, dragDepth - 1);
    if (!dragDepth) elements.dragOverlay.classList.add("hidden");
  });
  document.addEventListener("drop", (event) => {
    event.preventDefault();
    dragDepth = 0;
    elements.dragOverlay.classList.add("hidden");
    openDropped(event.dataTransfer?.files?.[0]);
  });

  // The app can find out where a dropped file is, which it needs to list it, to
  // read it again, and to open it again after an update.
  let droppedFile = null;
  function openDropped(file) {
    const shell = tauriInvoke && window.chrome?.webview;
    if (!file || !shell?.postMessageWithAdditionalObjects) return openFile(file);
    droppedFile = file;
    // Only text gets past the handler that Tauri has for these messages.
    shell.postMessageWithAdditionalObjects("drop", [file]);
  }
  window.addEventListener("shelldrop", ({ detail: path }) => {
    if (path) droppedFile.sheetviewPath = path;
    openFile(droppedFile);
  });

  async function openStartupFile() {
    const invoke = tauriInvoke;
    if (!invoke) return;
    try {
      const name = await invoke("startup_file_name");
      if (!name) return;
      const bytes = await invoke("read_startup_file");
      const path = await invoke("startup_file_path");
      const file = new File([new Uint8Array(bytes)], name);
      if (path) file.sheetviewPath = path;
      await openFile(file);
    } catch (error) {
      console.error("Failed to open the file passed to the app:", error);
      showToast(t("file.linkedFail"), true, 7000);
    }
  }

  let updateBusy = false;
  async function prepareUpdate(manual = false) {
    const invoke = tauriInvoke;
    if (!invoke || updateBusy) return;
    updateBusy = true;
    elements.updateCheck.disabled = true;
    elements.updateCheck.textContent = t("update.checking");
    try {
      const version = await invoke("prepare_update");
      if (version) {
        elements.updateMessage.textContent = t("update.downloaded", { version });
        elements.updateInstall.classList.remove("hidden");
        elements.updateBanner.classList.remove("hidden");
      } else {
        elements.updateBanner.classList.add("hidden");
        if (manual) showToast(t("update.current"));
      }
    } catch (error) {
      console.error("Update check or download failed:", error);
      if (manual) showToast(t("update.downloadFail"), true, 7000);
    } finally {
      updateBusy = false;
      elements.updateCheck.disabled = false;
      elements.updateCheck.textContent = t("update.check");
    }
  }

  async function installUpdate() {
    const invoke = tauriInvoke;
    if (!invoke || updateBusy) return;
    updateBusy = true;
    elements.updateCheck.disabled = true;
    elements.updateInstall.disabled = true;
    elements.updateMessage.textContent = t("update.installing");
    try {
      await invoke("install_update");
    } catch (error) {
      console.error("Update installation failed:", error);
      elements.updateMessage.textContent = t("update.installRetry");
      showToast(t("update.installFail"), true, 7000);
      updateBusy = false;
      elements.updateCheck.disabled = false;
      elements.updateInstall.disabled = false;
    }
  }

  function refreshChrome() {
    window.SheetviewI18n.apply(document);
    if (updateBusy) elements.updateCheck.textContent = t("update.checking");
    else elements.updateCheck.textContent = t("update.check");
    updateFreezeButton();
    updateFormulaButton();
    updateCalcButton();
    updateHiddenButton();
    updateOutlineControls();
    renderRecentFiles();
    updateFileMeta();
    if (!state.sheet) return;
    updateFilterNotice();
    updatePivotNotice();
    updateLimitNotice();
    updateDimensionText();
    updateSelectionBar();
    renderSheetObjects();
    renderTabs();
    state.rowRenderKey++;
    renderGridStructure();
    renderRows();
  }

  if (tauriInvoke) {
    elements.updateCheck.classList.remove("hidden");
    elements.updateCheck.addEventListener("click", () => prepareUpdate(true));
    elements.updateInstall.addEventListener("click", installUpdate);
    $("updateDismissButton").addEventListener("click", () => {
      elements.updateBanner.classList.add("hidden");
    });
    prepareUpdate();
  }

  let viewTimer = 0;
  $("viewFilter").addEventListener("input", () => {
    clearTimeout(viewTimer);
    viewTimer = setTimeout(() => {
      if (!state.sheet) return;
      state.viewQuery = $("viewFilter").value.trim();
      refreshViewFilter();
      rememberView();
    }, 160);
  });
  // A file opened from the system with the installed web version.
  window.addEventListener("sheetview-open", (event) => openFile(event.detail));
  refreshChrome();
  openStartupFile();
})();
