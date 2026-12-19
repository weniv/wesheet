// 탭 하나의 화면: 도구 막대, 수식 입력줄, 표, 시트 탭, AI 패널, 상태 줄.
// AI(MCP)가 보낸 부탁(ai:request)은 여기서 문서(lib/sheetDoc.js)에 넘겨 그 자리에서 실행하고, 고친 칸을 잠시 칠한다.
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { flushSync } from "react-dom";
import { createSheetDoc } from "./lib/sheetDoc.js";
import { aiLabel } from "./lib/aiLabels.js";
import { closeParens } from "./lib/formulaHelp.js";
import Grid from "./grid/Grid.jsx";
import Toolbar from "./components/Toolbar.jsx";
import FormulaBar from "./components/FormulaBar.jsx";
import SheetTabs from "./components/SheetTabs.jsx";
import FindBar from "./components/FindBar.jsx";
import ContextMenu from "./components/ContextMenu.jsx";
import AiPanel from "./components/AiPanel.jsx";
import StartScreen from "./components/StartScreen.jsx";
import PrintView from "./components/PrintView.jsx";
import { showPrintPreview } from "./print/preview.js";
import { sheetPages } from "./print/document.js";
import { nextLayout, waitForResources } from "./print/pages.js";
import { ChartSheetView } from "./lib/charts.jsx";
import FilterMenu from "./components/FilterMenu.jsx";
import { ShortcutsDialog, SizeDialog, SortDialog } from "./components/Dialogs.jsx";
import ChartDialog from "./components/ChartDialog.jsx";
import { imageFileBytes, pickImageFile } from "./lib/pictures.jsx";
import { addChart, addPicture, anchorRect, arrangeObject, chartDataRange, chartSpecOf, currentRegion, deleteObject, sheetObjects, setObjectRect, updateChart } from "../xlsx/objects.js";
import Icon from "./components/Icon.jsx";
import { cellKey, pxToWidth } from "../xlsx/workbook.js";
import { MAX_COLS, MAX_ROWS } from "./grid/geometry.js";
import { parseSheetRef, rangeToA1, toA1 } from "../xlsx/formula/refs.js";
import { editText, formatValue } from "../xlsx/numfmt.js";
import { FormulaError } from "../xlsx/formula/evaluate.js";
import { findCells } from "../xlsx/read.js";
import { parseCsv } from "../xlsx/csv.js";
import { shiftCells } from "../xlsx/structure.js";
import * as ops from "../xlsx/ops.js";
import { clearFilters, deleteVisibleRows, filterAt, filterHosts, reapplyFilters, removeAutoFilter, setAutoFilter, setColumnFilter, sortFilterRange, visibleRowSegments } from "../xlsx/filter.js";

const api = window.wsheet;
const ZOOMS = [50, 67, 75, 90, 100, 110, 125, 150, 175, 200, 250, 300];
const CLIP_TYPE = "web application/x-wenote-sheet";
const FIRST = { active: { row: 0, col: 0 }, range: { top: 0, left: 0, bottom: 0, right: 0 }, focus: { row: 0, col: 0 } };
const bookId = `${Date.now()}-${Math.random()}`;
const KEEP_FOCUS = new Set(["edit:find", "edit:replace", "sheet:rename", "help:shortcuts", "ai:log", "cols:width", "rows:height", "sort:dialog"]);
let lastCopy = null;

const errorText = (error) => error?.message || String(error);
const errorPayload = (error) => ({ error: { message: errorText(error), code: error?.name === "OpError" ? "OP" : "APP" } });

/** 행·열 전체를 고른 경우 실제로 쓰인 곳까지만 (모양 바꾸기 등이 백만 행을 돌지 않게) */
const clampRange = (sheet, range, active) => {
  const used = sheet.usedRange({ withStyles: true });
  const bottom = range.bottom >= MAX_ROWS - 1 ? Math.max(range.top, used?.bottom ?? 0, active.row) : range.bottom;
  const right = range.right >= MAX_COLS - 1 ? Math.max(range.left, used?.right ?? 0, active.col) : range.right;
  return { ...range, bottom, right };
};

/** 표시 형식의 소수 자릿수를 늘리거나 줄인다 */
const adjustDecimals = (code, delta) => {
  if (!code || code === "General") return delta > 0 ? "0.0" : "0";
  // 구역마다 따옴표 밖의 마지막 '0(.000)' 자리를 고친다 ("#,##0" → "#,##0.0", "0.00%" → "0.0%")
  return code
    .split(";")
    .map((section) => {
      const masked = section.replace(/"[^"]*"|\\./g, (part) => " ".repeat(part.length));
      const match = [...masked.matchAll(/0(\.0*)?/g)].pop();
      if (!match) return section;
      const decimals = Math.max(0, (match[1] ? match[1].length - 1 : 0) + delta);
      return `${section.slice(0, match.index)}0${decimals ? `.${"0".repeat(decimals)}` : ""}${section.slice(match.index + match[0].length)}`;
    })
    .join(";");
};

const App = () => {
  const [mode, setMode] = useState("loading");
  const [doc, setDoc] = useState(null);
  const [serial, setSerial] = useState(0);
  const [name, setName] = useState("");
  const [filePath, setFilePath] = useState(null);
  const [format, setFormat] = useState("xlsx");
  const [recentFiles, setRecentFiles] = useState([]);
  const [zoom, setZoomState] = useState(100);
  const [sheetIndex, setSheetIndex] = useState(0);
  const [selection, setSelectionState] = useState(FIRST);
  const [editing, setEditingState] = useState(null);
  const [findOpen, setFindOpen] = useState(null);
  const [menu, setMenu] = useState(null);
  const [filterMenu, setFilterMenu] = useState(null);
  // 고른 그림·차트 (개체 id)와 차트 창 { mode: "new"|"edit", id?, initial }
  const [objectSel, setObjectSelState] = useState(null);
  const objectSelRef = useRef(null);
  const setObjectSel = useCallback((id) => {
    objectSelRef.current = id;
    setObjectSelState(id);
  }, []);
  const [chartDialog, setChartDialog] = useState(null);
  const [aiOpen, setAiOpen] = useState(false);
  const [aiConnected, setAiConnected] = useState(false);
  const [aiFolders, setAiFolders] = useState([]);
  const [aiLog, setAiLog] = useState([]);
  const [aiBusy, setAiBusy] = useState(null);
  const [flashes, setFlashes] = useState([]);
  const [printing, setPrinting] = useState(false);
  const printBusy = useRef(false);
  const [notice, setNotice] = useState(null);
  // 열 너비·행 높이·정렬 대화상자 ({ kind, ... })
  const [dialog, setDialog] = useState(null);
  // 테두리 선 색 (다음에 긋는 테두리에 쓴다. null이면 검정)
  const [borderColor, setBorderColor] = useState(null);
  // 복사한 범위 ({ sheet, range, cut }) — 점선으로 보인다
  const [copied, setCopied] = useState(null);
  // 모양 복사: 다음에 고르는 범위에 입힐 모양 번호 ({ styles: number[][] })
  const [painter, setPainter] = useState(null);
  // 다음 붙여넣기의 옵션 (Ctrl+Shift+V·메뉴의 값만 붙여넣기 등이 정해 두고 paste 이벤트가 쓴다)
  const pasteMode = useRef({ mode: "all", at: 0 });
  const loadIdRef = useRef(undefined);
  const busyTimer = useRef(0);
  const state = useRef({});
  // 최신 선택·편집 상태: 키를 빠르게 연달아 누를 때 화면을 다시 그리기 전에도 바로 읽는다 (Grid의 live)
  const live = useRef({ selection: FIRST, editing: null });
  const setSelection = useCallback((next) => {
    const value = typeof next === "function" ? next(live.current.selection) : next;
    live.current = { ...live.current, selection: value };
    setSelectionState(value);
  }, []);
  const setEditing = useCallback((next) => {
    const value = typeof next === "function" ? next(live.current.editing) : next;
    live.current = { ...live.current, editing: value };
    setEditingState(value);
  }, []);

  const wb = doc?.wb || null;
  const sheets = wb ? wb.sheets : [];
  const sheet = wb ? (sheets[sheetIndex]?.isWorksheet ? sheets[sheetIndex] : wb.worksheets[0]) : null;
  // 차트 시트를 고르면 표 대신 차트를 보인다 (편집 명령은 첫 일반 시트에 그대로 간다)
  const chartSheet = wb && sheets[sheetIndex]?.kind === "chartsheet" ? sheets[sheetIndex] : null;
  state.current = {
    doc,
    wb,
    sheet,
    chartSheet,
    name,
    filePath,
    format,
    sheetIndex,
    get selection() {
      return live.current.selection;
    },
    get editing() {
      return live.current.editing;
    },
  };

  const flash = useCallback((message, kind = "info") => setNotice({ message, kind, id: Date.now() }), []);

  // 도구 막대·메뉴·시트 탭을 누른 뒤 키보드가 다시 표로 가게 한다 (찾기 막대·대화상자·수식 입력줄에 있으면 그대로)
  const focusGrid = useCallback((force = false) => {
    requestAnimationFrame(() => {
      const el = document.querySelector(".grid .cell-editor");
      const current = document.activeElement;
      if (!el || el === current) return;
      if (!force && current?.closest?.(".findbar, .dialog, .formula-bar, .sheet-rename, .filter-menu, .popover, .context-menu")) return;
      el.focus({ preventScroll: true });
    });
  }, []);
  // 다른 시트의 개체 id는 표가 무시하므로, 고르기는 문서가 바뀔 때만 푼다
  useEffect(() => setObjectSel(null), [doc, setObjectSel]);
  useEffect(() => {
    if (!notice) return undefined;
    const timer = setTimeout(() => setNotice(null), notice.kind === "error" ? 6000 : 2600);
    return () => clearTimeout(timer);
  }, [notice]);

  const setZoom = useCallback((value) => {
    setZoomState((current) => {
      const next = Math.max(30, Math.min(400, Math.round(typeof value === "function" ? value(current) : value)));
      api.setZoom(next);
      return next;
    });
  }, []);

  // ── 열기 ──
  const setup = useCallback(
    (payload) => {
      if (!payload) return;
      loadIdRef.current = payload.loadId;
      setRecentFiles(payload.recentFiles || []);
      setZoomState(payload.zoom || 100);
      setAiConnected(!!payload.aiConnected);
      setAiFolders(payload.aiFolders || []);
      setFilePath(payload.filePath || null);
      setName(payload.name || "");
      setFormat(payload.format || "xlsx");
      setEditing(null);
      setSelection(FIRST);
      if (payload.bytes || payload.newDocument) {
        try {
          const created = createSheetDoc({ bytes: payload.bytes || null, fileName: payload.filePath || payload.name || "" });
          setDoc(created);
          setSheetIndex(created.wb.activeSheetIndex);
          setMode("doc");
          window.__sheetDoc = created;
          api.ready(true, payload.loadId);
          if (created.wb.calcIssues.length) flash(`이 앱이 계산하지 못하는 함수(${created.wb.calcIssues.slice(0, 4).join(", ")})는 파일에 저장된 값을 보여 줘요.`);
        } catch (error) {
          setMode("start");
          api.ready(false, payload.loadId);
          flash(`파일을 열지 못했어요: ${errorText(error)}`, "error");
        }
      } else {
        setDoc(null);
        setMode("start");
        api.ready(false, payload.loadId);
      }
    },
    [flash]
  );

  useEffect(() => {
    api.getInitialDocument().then(setup);
    const offs = [
      api.on("doc:load", setup),
      api.on("app:recent", setRecentFiles),
      // 메인이 띄우는 짧은 알림 (예: Claude Code를 새 창에서 열었어요)
      api.on("app:notice", (notice) => notice?.message && flash(notice.message, notice.kind)),
      api.on("ai:settings", (settings) => {
        if (settings.aiFolders) setAiFolders(settings.aiFolders);
        if (settings.aiConnected !== undefined) setAiConnected(settings.aiConnected);
      }),
    ];
    return () => offs.forEach((off) => off());
  }, [setup, flash]);

  useEffect(() => (doc ? doc.subscribe((info) => setSerial(info.serial)) : undefined), [doc]);
  useEffect(() => {
    if (doc) api.setDirty(doc.dirty);
  }, [doc, serial]);
  useEffect(() => {
    if (sheet) api.setActiveSheet(sheet.name);
  }, [sheet, serial]);
  // 시트를 지워 번호가 넘치면 맞춘다
  useEffect(() => {
    if (wb && sheetIndex >= wb.sheets.length) setSheetIndex(Math.max(0, wb.sheets.length - 1));
  }, [wb, serial, sheetIndex]);

  // ── 편집 ──
  const edit = useCallback(
    (label, change) => {
      const { doc: current } = state.current;
      if (!current) return null;
      try {
        return current.edit(label, change);
      } catch (error) {
        flash(errorText(error), "error");
        return null;
      }
    },
    [flash]
  );

  const activeEditText = useCallback(() => {
    const { wb: book, sheet: target, selection: sel } = state.current;
    if (!target) return "";
    const cell = target.cells.get(cellKey(sel.active.row, sel.active.col));
    if (!cell) return "";
    if (cell.f !== null) return `=${cell.f}`;
    const value = cell.v;
    if (value instanceof FormulaError) return value.code;
    return editText(value, book.styles.look(cell.s).numFmt, { date1904: book.date1904 });
  }, []);

  const startEdit = useCallback(
    (initial, editMode = "edit", source = "cell") => {
      const { selection: sel, sheet: target } = state.current;
      if (!target) return;
      setEditing({ row: sel.active.row, col: sel.active.col, text: initial === null || initial === undefined ? activeEditText() : initial, mode: editMode, source });
    },
    [activeEditText]
  );

  const commitEdit = useCallback(
    (text, { move = false } = {}) => {
      const { editing: current, sheet: target, selection: sel } = state.current;
      const value = closeParens(text ?? current?.text);
      const row = current ? current.row : sel.active.row;
      const col = current ? current.col : sel.active.col;
      setEditing(null);
      if (value === undefined) return;
      if (!current && value === activeEditText()) return;
      if (current && value === activeEditText()) {
        if (move) setSelection({ active: { row: row + 1, col }, range: { top: row + 1, left: col, bottom: row + 1, right: col }, focus: { row: row + 1, col } });
        return;
      }
      const done = edit("type", (book) => ops.setCellInput(book, target, row, col, value));
      // 칸을 고치면 복사한 범위 점선을 지운다 (엑셀과 같다. 붙여넣기는 그대로 된다)
      if (done !== null) setCopied(null);
      if (done === null && /^=/.test(value)) setEditing({ row, col, text: value, mode: "edit", source: "cell" });
      else if (move) setSelection({ active: { row: row + 1, col }, range: { top: row + 1, left: col, bottom: row + 1, right: col }, focus: { row: row + 1, col } });
    },
    [edit, activeEditText]
  );

  const cancelEdit = useCallback(() => setEditing(null), []);

  // ── 저장 ──
  const save = useCallback(
    async ({ saveAs = false, target = null, quiet = false } = {}) => {
      const { doc: current, filePath: path, format: kind, name: title } = state.current;
      if (!current) return null;
      if (state.current.editing) commitEdit(null);
      let destination = target || (saveAs ? null : path);
      let fmt = (destination || "").split(".").pop().toLowerCase();
      if (!destination) {
        destination = await api.pickSavePath({ suggestedName: title.replace(/\.[^.]+$/, ""), format: kind === "xlsm" ? "xlsm" : saveAs ? kind : kind === "csv" || kind === "tsv" ? kind : "xlsx" });
        if (!destination) return null;
        fmt = destination.split(".").pop().toLowerCase();
      }
      if ((fmt === "csv" || fmt === "tsv") && !quiet) {
        const losses = current.csvLosses();
        if (losses.length) {
          const answer = await api.ask({
            message: `${fmt.toUpperCase()}로 저장하면 사라지는 것이 있어요.`,
            detail: `${losses.join(", ")}\n\nxlsx로 저장하면 모두 지켜져요.`,
            buttons: [`${fmt.toUpperCase()}로 저장`, "xlsx로 저장", "취소"],
            type: "warning",
          });
          if (answer === 2) return null;
          if (answer === 1) {
            const other = await api.pickSavePath({ suggestedName: title.replace(/\.[^.]+$/, ""), format: "xlsx" });
            if (!other) return null;
            destination = other;
            fmt = other.split(".").pop().toLowerCase();
          }
        }
      }
      if (fmt === "xlsx" && !quiet && current.hasMacros()) {
        const answer = await api.ask({
          message: "xlsx로 저장하면 매크로가 사라져요.",
          detail: "이 파일에는 매크로(VBA)가 들어 있어요. 매크로를 지키려면 xlsm으로 저장해 주세요.",
          buttons: ["매크로 없이 저장", "xlsm으로 저장", "취소"],
          type: "warning",
        });
        if (answer === 2) return null;
        if (answer === 1) {
          const other = await api.pickSavePath({ suggestedName: title.replace(/\.[^.]+$/, ""), format: "xlsm" });
          if (!other) return null;
          destination = other;
          fmt = other.split(".").pop().toLowerCase();
        }
      }
      if (quiet) {
        // 묻지 않는 저장(AI)은 매크로를 조용히 지우지 않고 거절한다
        const notice = current.macroLossNotice(fmt);
        if (notice) {
          flash(notice, "error");
          return { error: notice };
        }
      }
      let bytes;
      // 저장하는 동안 새로 고친 내용은 저장된 것으로 치지 않도록, 바이트를 만드는 순간의 상태를 기억한다
      const savedVersion = current.version;
      try {
        bytes = current.toBytes(fmt);
      } catch (error) {
        flash(`저장할 내용을 만들지 못했어요: ${errorText(error)}`, "error");
        return { error: errorText(error) };
      }
      let result = await api.save({ bytes, target: destination });
      if (result.conflict && !quiet) {
        // 열 때와 달라진 파일: 덮어쓸지, 다른 이름으로 둘 다 남길지, 그만둘지 묻는다
        const answer = await api.ask({
          message: "다른 프로그램에서 이 파일을 고쳤어요.",
          detail: "지금 저장하면 그 프로그램에서 고친 내용이 사라져요. 다른 이름으로 저장하면 두 내용을 모두 남길 수 있어요.",
          buttons: ["덮어쓰기", "다른 이름으로 저장", "취소"],
          type: "warning",
        });
        if (answer === 2) return null;
        if (answer === 1) return save({ saveAs: true });
        result = await api.save({ bytes, target: destination, force: true });
      }
      if (result.error) {
        flash(result.error, "error");
        return result;
      }
      current.markSaved(savedVersion);
      setFilePath(result.filePath);
      setName(result.name);
      setFormat(fmt);
      flash(`저장했어요: ${result.name}`);
      return result;
    },
    [flash, commitEdit]
  );

  useEffect(
    () =>
      api.on("app:close-request", async () => {
        const result = await save();
        api.answerClose(!!result && !result.error);
      }),
    [save]
  );

  const previewPrint = useCallback(async (primary) => {
    if (printBusy.current) return;
    printBusy.current = true;
    try {
      flushSync(() => setPrinting(true));
      const source = document.querySelector(".app > .print-view");
      await waitForResources(source);
      await nextLayout();
      return await showPrintPreview({
        pages: sheetPages(source), title: `${state.current.name} · ${state.current.chartSheet?.name || state.current.sheet.name} (현재 시트)`, primary,
        onPrint: () => api.print(),
        onExportPdf: () => api.exportPdf({ suggestedName: state.current.name.replace(/\.[^.]+$/, "") }),
      });
    } catch (error) {
      flash(error.message || "인쇄를 준비하지 못했어요.", "error");
    } finally {
      setPrinting(false);
      printBusy.current = false;
    }
  }, [flash]);

  // ── 복사·붙여넣기 ──
  const copy = useCallback((data, cut = false) => {
    const { wb: book, sheet: target, selection: sel } = state.current;
    const range = clampRange(target, sel.range, sel.active);
    if ((range.bottom - range.top + 1) * (range.right - range.left + 1) > 200000) {
      flash("한 번에 복사할 수 있는 칸이 너무 많아요.", "error");
      return;
    }
    const lines = [];
    const cells = [];
    // 자동 필터로 거른 행은 복사하지 않는다 (엑셀과 같다)
    const visible = visibleRowSegments(book, target, range);
    const sourceRows = [];
    for (let row = range.top; row <= range.bottom; row += 1) {
      if (!visible.some((part) => row >= part.top && row <= part.bottom)) continue;
      sourceRows.push(row);
      const line = [];
      const items = [];
      for (let col = range.left; col <= range.right; col += 1) {
        const cell = target.cells.get(cellKey(row, col));
        const value = target.value(row, col);
        const text = cell ? formatValue(value, book.styles.look(cell.s).numFmt, { date1904: book.date1904 }).text : "";
        line.push(/[\t\n"]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text);
        // v는 보이는 값 (수식이면 계산한 값: 값만 붙여넣기에 쓴다)
        const shown = cell && cell.f !== null ? value : cell?.v;
        // 오류 값은 글로 담고 e로 표시한다 (값만 붙여넣기에서 오류 값으로 되돌린다)
        items.push(cell ? { v: shown instanceof FormulaError ? shown.code : shown ?? null, ...(shown instanceof FormulaError ? { e: true } : {}), f: cell.f, s: cell.s } : null);
      }
      lines.push(line.join("\t"));
      cells.push(items);
    }
    const text = lines.join("\r\n");
    // 거른 행을 건너뛰었으면 줄마다 원래 행을 적어 둔다 (붙여 넣을 때 수식 참조를 맞게 옮기려고)
    const payload = { bookId, origin: { row: range.top, col: range.left, sheet: target.name, ...(sourceRows.length !== range.bottom - range.top + 1 ? { rows: sourceRows } : {}) }, cells };
    lastCopy = { text, payload };
    // 복사한 범위에 점선 (Esc로 지운다)
    setCopied({ sheet: target, range: { ...range }, cut });
    data?.setData("text/plain", text);
    try {
      data?.setData(CLIP_TYPE, JSON.stringify(payload));
    } catch {
      // 따로 쓸 수 없으면 이 탭 안에서만 lastCopy로 붙여 넣는다
    }
    if (cut) edit("cut", (b) => visible.forEach((part) => ops.clearRange(b, target, part, "all")));
  }, [edit, flash]);

  // ── 그림·차트 ──
  /** 그림 파일들을 칸에 넣는다 (여러 장이면 조금씩 아래로) */
  const insertImages = useRef(null);
  insertImages.current = async (files, cell) => {
    const { doc: current, sheet: target } = state.current;
    if (!current || !target) return;
    let made = null;
    for (const [index, file] of files.slice(0, 10).entries()) {
      try {
        const bytes = await imageFileBytes(file);
        made = current.edit("picture", (b) => addPicture(b, target, { bytes, name: String(file.name || "").replace(/\.[^.]+$/, ""), cell: { row: cell.row + index * 2, col: cell.col + index } }));
      } catch (error) {
        flash(errorText(error), "error");
      }
    }
    if (made) setObjectSel(made.id);
  };

  const openChartDialog = useCallback(
    (id = null) => {
      const { wb: book, sheet: target, selection: sel } = state.current;
      if (!book || !target) return;
      if (id) {
        const item = sheetObjects(book, target).find((entry) => entry.id === id);
        if (!item) return;
        if (item.kind !== "chart") return;
        const spec = chartSpecOf(book, item.chartPath);
        if (!spec) {
          flash("이 차트는 이 앱에서 고칠 수 없는 종류예요. 옮기기·크기 바꾸기·지우기는 돼요.");
          return;
        }
        const block = chartDataRange(spec);
        const sameSheet = block && block.sheet.toLowerCase() === target.name.toLowerCase();
        const rangeText = block ? (sameSheet ? rangeToA1(block.range) : block.text) : "";
        setChartDialog({ mode: "edit", id, initial: { type: spec.type, grouping: spec.grouping, title: spec.title, legend: spec.legend, labels: spec.labels, xTitle: spec.xTitle, yTitle: spec.yTitle, range: rangeText, by: "auto" }, rangeText });
        return;
      }
      const range = clampRange(target, sel.range, sel.active);
      const multi = range.bottom > range.top || range.right > range.left;
      const region = multi ? range : currentRegion(target, sel.active.row, sel.active.col);
      setChartDialog({ mode: "new", initial: { range: region ? rangeToA1(region) : "" } });
    },
    [flash]
  );

  /** 차트 창의 [넣기]·[바꾸기]: 실패하면 창에 보일 글을 돌려준다 */
  const applyChart = useCallback(
    (values) => {
      const { doc: current, wb: book, sheet: target } = state.current;
      const dialog = chartDialog;
      if (!current || !dialog) return null;
      const options = { type: values.type, grouping: values.grouping, labels: values.labels, xTitle: values.xTitle, yTitle: values.yTitle, by: values.by };
      const rangeText = String(values.range || "").trim();
      let data = null;
      if (rangeText && (dialog.mode === "new" || rangeText !== dialog.rangeText || values.by !== "auto")) {
        const parsed = parseSheetRef(rangeText);
        if (!parsed) return `범위를 읽을 수 없어요: ${rangeText} ("A1:D13" 꼴)`;
        const dataSheet = parsed.sheet ? book.sheet(parsed.sheet) : target;
        if (!dataSheet?.isWorksheet) return `'${parsed.sheet}' 시트가 없어요.`;
        data = { range: parsed.range, dataSheet };
      }
      try {
        if (dialog.mode === "new") {
          if (!data) return "데이터 범위를 주세요 (예: A1:D13).";
          const made = current.edit("chart", (b) =>
            addChart(b, target, { ...options, ...data, title: values.title.trim() ? values.title : undefined, legend: values.legend === "auto" ? undefined : values.legend })
          );
          setChartDialog(null);
          setSelection({ active: made.cell, range: { top: made.cell.row, left: made.cell.col, bottom: made.cell.row, right: made.cell.col }, focus: made.cell });
          setObjectSel(made.id);
          return null;
        }
        current.edit("chart", (b) => updateChart(b, target, dialog.id, { ...options, ...(data || {}), title: values.title, legend: values.legend }));
        setChartDialog(null);
        setObjectSel(dialog.id);
        return null;
      } catch (error) {
        return errorText(error);
      }
    },
    [chartDialog, setObjectSel]
  );

  /**
   * @param {"all"|"values"|"formats"|"transpose"} mode 붙여넣기 옵션 (값만·모양만·행열 바꿈)
   */
  const paste = useCallback(
    (data, mode = "all") => {
      const { sheet: target, selection: sel } = state.current;
      const text = data?.getData("text/plain") ?? "";
      const imageFile = [...(data?.files || [])].find((file) => file.type.startsWith("image/"));
      if (imageFile && !text.trim()) {
        insertImages.current([imageFile], sel.active);
        return;
      }
      let payload = null;
      try {
        const raw = data?.getData(CLIP_TYPE);
        if (raw) payload = JSON.parse(raw);
      } catch {
        payload = null;
      }
      if (!payload && lastCopy && lastCopy.text === text) payload = lastCopy.payload;
      const { top, left } = sel.range;
      const transpose = mode === "transpose";
      if (payload) {
        const sameBook = payload.bookId === bookId;
        const height = payload.cells.length;
        const width = payload.cells[0]?.length || 0;
        const done = edit("paste", (b) => ops.pasteCells(b, target, top, left, payload.cells, { origin: payload.origin, sameBook, transpose, mode: transpose ? "all" : mode }));
        if (!done) return;
        setSelection({ ...sel, range: { top, left, bottom: top + (transpose ? width : height) - 1, right: left + (transpose ? height : width) - 1 } });
        // 잘라 낸 것을 붙이면 점선을 지운다 (엑셀과 같다)
        setCopied((current) => (current?.cut ? null : current));
        return;
      }
      if (!text) return;
      if (mode === "formats") {
        flash("모양만 붙이기는 이 앱에서 복사한 칸만 돼요.", "error");
        return;
      }
      let rows = parseCsv(text.replace(/\r?\n$/, ""), { delimiter: "\t" });
      if (transpose) {
        const width = Math.max(...rows.map((line) => line.length));
        rows = Array.from({ length: width }, (_, c) => rows.map((line) => line[c] ?? ""));
      }
      // 한 칸을 여러 칸에 붙이면 고른 칸 모두에
      const range = clampRange(target, sel.range, sel.active);
      const single = rows.length === 1 && rows[0].length === 1 && (range.bottom > range.top || range.right > range.left);
      if (single) {
        // 한 값을 걸러진 범위에 붙이면 보이는 칸에만 (엑셀과 같다)
        const parts = visibleRowSegments(state.current.wb, target, range);
        edit("paste", (b) => parts.forEach((part) => ops.pasteText(b, target, part.top, part.left, Array.from({ length: part.bottom - part.top + 1 }, () => Array.from({ length: part.right - part.left + 1 }, () => rows[0][0])), { formulas: mode !== "values" })));
        setSelection({ ...sel, range });
        return;
      }
      const grid = rows;
      // 값만 붙여넣기면 "=…" 글도 수식이 아니라 글자로
      edit("paste", (b) => ops.pasteText(b, target, top, left, grid, { formulas: mode !== "values" }));
      setSelection({ ...sel, range: { top, left, bottom: top + grid.length - 1, right: left + Math.max(...grid.map((line) => line.length)) - 1 } });
    },
    [edit, flash]
  );

  /**
   * 메뉴의 잘라내기·복사·붙여넣기(옵션 포함)는 시스템 클립보드 이벤트로 한다 (이벤트가 칸 글 상자에서 나게 먼저 초점을 준다). 데스크톱은 앱(main)이 붙여넣기를 보낸다.
   * 브라우저(웹판)는 execCommand("paste")를 막으므로 그때는 클립보드 API로 읽고, 그것도 막히면 단축키를 알린다.
   */
  const menuClipboard = useCallback(
    async (command) => {
      document.querySelector(".grid .cell-editor")?.focus({ preventScroll: true });
      if (command === "menu:copy" || command === "menu:cut") {
        if (api.clipboard) api.clipboard(command === "menu:copy" ? "copy" : "cut");
        else document.execCommand(command === "menu:copy" ? "copy" : "cut");
        return;
      }
      const mode = command.startsWith("paste:") ? command.slice(6) : "all";
      pasteMode.current = { mode, at: Date.now() };
      // 데스크톱: 앱이 이 탭에 붙여넣기를 보낸다 (paste 이벤트가 온다)
      if (api.clipboard) {
        api.clipboard("paste");
        return;
      }
      if (document.execCommand("paste")) return;
      pasteMode.current = { mode: "all", at: 0 };
      try {
        const text = await navigator.clipboard.readText();
        paste({ getData: (type) => (type === "text/plain" ? text : "") }, mode);
      } catch {
        flash(`이 브라우저는 메뉴로 붙여넣기를 막아요. ${mode === "values" ? "Ctrl+Shift+V" : "Ctrl+V"}로 붙여 넣어 주세요.`, "error");
      }
    },
    [paste, flash]
  );

  // ── 명령 (메뉴·도구 막대·단축키) ──
  const runCommand = useCallback(
    async (command, value) => {
      const { doc: current, wb: book, sheet: target, selection: sel } = state.current;
      if (!current || !target) {
        if (command === "help:shortcuts") setDialog({ kind: "shortcuts" });
        return null;
      }
      // 차트 시트를 보는 동안에는 보이지 않는 시트를 고치지 않는다
      const viewOnly = ["save", "saveAs", "print", "exportPdf", "edit:undo", "edit:redo", "ai:log", "help:shortcuts", "zoom:in", "zoom:out", "zoom:reset", "sheet:add", "sheet:next", "sheet:prev"];
      if (state.current.chartSheet && !viewOnly.includes(command)) {
        flash("차트 시트는 보기만 해요. 고치려면 아래에서 일반 시트를 골라 주세요.");
        return null;
      }
      if (state.current.editing && !["clipboard:copy", "clipboard:cut", "clipboard:paste", "edit:fillSelection", "paste:mode"].includes(command)) commitEdit(null);
      const range = clampRange(target, sel.range, sel.active);
      const look = book.styles.look(ops.styleFor(target, sel.active.row, sel.active.col));
      // 지우기·모양은 자동 필터로 거른 행을 건너뛴다 (보이는 행에만, 엑셀과 같다)
      const visible = (b) => visibleRowSegments(b, target, range);
      const format = (change, label = "format") =>
        edit(label, (b) => {
          const parts = visible(b);
          // 바깥 테두리는 보이는 첫 행~끝 행을 한 틀로 (조각마다 테두리가 생기지 않게)
          const frame = parts.length ? { ...range, top: parts[0].top, bottom: parts[parts.length - 1].bottom } : range;
          parts.forEach((part) => ops.formatRange(b, target, part, change, { frame }));
        });
      const rowsCount = range.bottom - range.top + 1;
      const colsCount = range.right - range.left + 1;
      switch (command) {
        case "save":
          return save();
        case "saveAs":
          return save({ saveAs: true });
        case "print":
          return previewPrint("print");
        case "exportPdf":
          return previewPrint("pdf");
        case "edit:undo":
          if (!current.undo()) flash("되돌릴 것이 없어요.");
          return null;
        case "edit:redo":
          return current.redo();
        case "edit:selectAll":
          return setSelection({ active: sel.active, range: { top: 0, left: 0, bottom: MAX_ROWS - 1, right: MAX_COLS - 1 }, focus: sel.focus });
        case "edit:clear":
          return edit("clear", (b) => visible(b).forEach((part) => ops.clearRange(b, target, part, "values")));
        case "edit:fillDown":
        case "edit:fillRight": {
          const down = command === "edit:fillDown";
          if (down ? rowsCount < 2 : colsCount < 2) return null;
          // 자동 필터로 거른 행은 건너뛴다 (엑셀과 같다)
          const parts = visibleRowSegments(book, target, range);
          const skipRows = new Set();
          if (parts.length !== 1 || parts[0].top !== range.top || parts[0].bottom !== range.bottom) {
            for (let row = range.top; row <= range.bottom; row += 1) if (!parts.some((part) => row >= part.top && row <= part.bottom)) skipRows.add(row);
          }
          return edit("fill", (b) => ops.fillRange(b, target, range, down ? "down" : "right", { skipRows }));
        }
        case "edit:find":
          return setFindOpen("find");
        case "edit:replace":
          return setFindOpen("replace");
        case "clipboard:copy":
          return copy(value);
        case "clipboard:cut":
          return copy(value, true);
        case "menu:copy":
        case "menu:cut":
        case "menu:paste":
        case "paste:values":
        case "paste:formats":
        case "paste:transpose":
          return menuClipboard(command);
        case "clipboard:paste": {
          // Ctrl+Shift+V·메뉴가 방금 정한 옵션이 있으면 그것으로 (잠깐만 유효)
          const { mode, at } = pasteMode.current;
          pasteMode.current = { mode: "all", at: 0 };
          return paste(value, Date.now() - at < 3000 ? mode : "all");
        }
        case "paste:mode":
          pasteMode.current = { mode: value || "all", at: Date.now() };
          return null;
        case "edit:escape":
          setCopied(null);
          if (painter) flash("모양 복사를 그만뒀어요.");
          setPainter(null);
          return null;
        case "edit:fillSelection": {
          // Ctrl+Enter: 고른 칸 모두에 같은 글 (거른 행은 건너뛴다). 수식은 친 칸(활성 칸) 기준으로 칸마다 옮긴다
          const text = closeParens(value ?? "");
          const typing = state.current.editing;
          setEditing(null);
          const merge = target.mergeAt(sel.active.row, sel.active.col);
          const anchor = merge ? { row: merge.top, col: merge.left } : sel.active;
          let done;
          if (rowsCount * colsCount === 1) done = edit("type", (b) => ops.setCellInput(b, target, sel.active.row, sel.active.col, text));
          else {
            const parts = visibleRowSegments(book, target, range);
            const skipRows = new Set();
            for (let row = range.top; row <= range.bottom; row += 1) if (!parts.some((part) => row >= part.top && row <= part.bottom)) skipRows.add(row);
            done = edit("type", (b) => ops.fillInput(b, target, range, text, { skipRows, anchor }));
          }
          // 틀린 수식이면 친 글을 그대로 두고 고치게 한다 (Enter와 같다)
          if (done === null && typing) setEditing({ ...typing, text, point: null });
          return done;
        }
        case "formula:autosum": {
          // Alt+=: 한 칸이면 위(없으면 왼쪽)로 이어지는 숫자의 SUM을 칸에 쳐 둔다(Enter로 넣는다). 범위를 골랐으면 열마다 아래 칸에 합계
          if (rowsCount * colsCount === 1) {
            const area = ops.autoSumRange(target, sel.active.row, sel.active.col);
            const ref = area ? rangeToA1(area) : "";
            const point = area ? { start: 5, end: 5 + ref.length, anchor: { row: area.top, col: area.left }, cell: { row: area.bottom, col: area.right } } : null;
            setEditing({ row: sel.active.row, col: sel.active.col, text: `=SUM(${ref})`, mode: "enter", source: "cell", point });
            requestAnimationFrame(() => {
              const el = document.querySelector(".grid .cell-editor");
              const caret = area ? point.end : 5;
              el?.focus({ preventScroll: true });
              el?.setSelectionRange(caret, caret);
            });
            return null;
          }
          // 범위를 골랐으면: 마지막 줄이 비었으면 그 자리에, 아니면 바로 아래(한 행이면 오른쪽)에. 내용이 있는 칸은 덮어쓰지 않는다
          const { items, skipped } = ops.autoSumTargets(target, range);
          if (skipped.length) flash(`합계를 넣을 칸(${skipped.slice(0, 4).join(", ")}${skipped.length > 4 ? " …" : ""})에 이미 내용이 있어 그곳은 넣지 않았어요.`, items.length ? "info" : "error");
          if (!items.length) return null;
          return edit("autosum", (b) => ops.writeFormulas(b, target, items, { checkSafety: false }));
        }
        case "select:rows":
          return setSelection({ active: sel.active, range: { top: sel.range.top, bottom: sel.range.bottom, left: 0, right: MAX_COLS - 1 }, focus: sel.focus });
        case "select:cols":
          return setSelection({ active: sel.active, range: { left: sel.range.left, right: sel.range.right, top: 0, bottom: MAX_ROWS - 1 }, focus: sel.focus });
        case "rows:hide":
        case "cols:hide": {
          const rows = command === "rows:hide";
          const done = edit("hide", (b) => (rows ? ops.setRowsHidden(b, target, range.top, range.bottom, true) : ops.setColsHidden(b, target, range.left, range.right, true)));
          if (!done) return null;
          // 활성 칸이 숨었으면 다음 보이는 칸으로
          let row = sel.active.row;
          let col = sel.active.col;
          if (rows) while (row < MAX_ROWS - 1 && target.rowHidden(row)) row += 1;
          else while (col < MAX_COLS - 1 && target.colHidden(col)) col += 1;
          setSelection({ active: { row, col }, range: { top: row, left: col, bottom: row, right: col }, focus: { row, col } });
          return done;
        }
        case "rows:unhide":
        case "cols:unhide": {
          // 고른 범위 안에서 숨은 곳만 (시트 전체를 골랐으면 모두)
          const rows = command === "rows:unhide";
          const done = edit("unhide", (b) => (rows ? ops.setRowsHidden(b, target, sel.range.top, sel.range.bottom, false) : ops.setColsHidden(b, target, sel.range.left, sel.range.right, false)));
          if (done && !done.count) flash(`고른 범위에 숨은 ${rows ? "행" : "열"}이 없어요. 숨은 ${rows ? "행의 위아래 행" : "열의 양옆 열"}을 함께 골라 주세요.`);
          return done;
        }
        case "sheet:next":
        case "sheet:prev": {
          const list = book.sheets.map((item, index) => ({ item, index })).filter(({ item }) => item.state === "visible" && (item.isWorksheet || item.kind === "chartsheet"));
          const here = list.findIndex(({ index }) => index === state.current.sheetIndex);
          const next = list[here + (command === "sheet:next" ? 1 : -1)];
          if (next) {
            setSheetIndex(next.index);
            setSelection(FIRST);
          }
          return null;
        }
        case "format:painter": {
          if (painter) {
            setPainter(null);
            return null;
          }
          if (rowsCount * colsCount > 10000) return flash("모양 복사는 1만 칸까지 골라 주세요.", "error");
          const styles = [];
          for (let row = range.top; row <= range.bottom; row += 1) {
            const line = [];
            for (let col = range.left; col <= range.right; col += 1) line.push(ops.styleFor(target, row, col));
            styles.push(line);
          }
          setPainter({ styles });
          flash("모양을 입힐 칸을 눌러(끌어) 골라요. Esc는 그만두기.");
          return null;
        }
        case "insert:time": {
          const now = new Date();
          return edit("type", (b) => ops.setCellInput(b, target, sel.active.row, sel.active.col, `${String(now.getHours()).padStart(2, "0")}:${String(now.getMinutes()).padStart(2, "0")}`));
        }
        case "insert:chart":
          return openChartDialog();
        case "insert:image": {
          const file = await pickImageFile();
          if (file) await insertImages.current([file], state.current.selection.active);
          return null;
        }
        case "object:front":
        case "object:forward":
        case "object:backward":
        case "object:back": {
          const id = objectSelRef.current;
          if (!id || !sheetObjects(book, target).some((item) => item.id === id)) {
            flash("그림이나 차트를 먼저 눌러 골라 주세요.");
            return null;
          }
          const done = edit("arrange", (b) => arrangeObject(b, target, id, command.split(":")[1]));
          if (done) setObjectSel(done.id);
          return done;
        }
        case "object:edit":
          return objectSelRef.current ? openChartDialog(objectSelRef.current) : null;
        case "object:delete": {
          const id = objectSelRef.current;
          if (!id || !sheetObjects(book, target).some((item) => item.id === id)) return null;
          setObjectSel(null);
          return edit("delete", (b) => deleteObject(b, target, id));
        }
        case "insert:today": {
          const now = new Date();
          return edit("type", (b) => ops.setCellInput(b, target, sel.active.row, sel.active.col, `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}-${String(now.getDate()).padStart(2, "0")}`));
        }
        case "format:bold":
          return format({ bold: !look.font.bold });
        case "format:italic":
          return format({ italic: !look.font.italic });
        case "format:underline":
          return format({ underline: !look.font.underline });
        case "format:strike":
          return format({ strike: !look.font.strike });
        case "format:wrap":
          return format({ wrap: !look.align.wrap });
        case "size":
          return format({ size: value });
        case "fontColor":
          return format({ color: value });
        case "fillColor":
          return format({ fill: value });
        case "align:left":
        case "align:center":
        case "align:right": {
          const side = command.split(":")[1];
          return format({ horizontal: look.align.horizontal === side ? "general" : side });
        }
        case "border:all":
        case "border:outline":
        case "border:inner":
        case "border:top":
        case "border:bottom":
        case "border:none":
          return format({ border: command.split(":")[1], ...(borderColor ? { borderColor } : {}) });
        case "borderColor":
          setBorderColor(value || null);
          flash(`테두리 선 색을 ${value || "검정"}(으)로 했어요. 테두리를 고르면 이 색으로 그어요.`);
          return null;
        case "font":
          return value ? format({ font: value }) : null;
        case "valign:top":
        case "valign:center":
        case "valign:bottom":
          return format({ vertical: command.split(":")[1] });
        case "format:clear":
          return edit("format", (b) => visible(b).forEach((part) => ops.clearRange(b, target, part, "formats")));
        case "format:merge": {
          if (target.mergeAt(sel.active.row, sel.active.col) && rowsCount * colsCount === 1) return edit("unmerge", (b) => ops.unmergeRange(b, target, range));
          if (target.meta.merges.some((m) => !(m.bottom < range.top || m.top > range.bottom || m.right < range.left || m.left > range.right)) && rowsCount * colsCount > 1) {
            const covered = target.meta.merges.find((m) => m.top === range.top && m.left === range.left && m.bottom === range.bottom && m.right === range.right);
            if (covered) return edit("unmerge", (b) => ops.unmergeRange(b, target, range));
          }
          if (rowsCount * colsCount < 2) return null;
          const filled = [];
          for (const cell of target.cells.values()) {
            if (cell.row < range.top || cell.row > range.bottom || cell.col < range.left || cell.col > range.right || (cell.row === range.top && cell.col === range.left)) continue;
            if (cell.f !== null || (cell.v !== null && cell.v !== "")) filled.push(cell);
          }
          if (filled.length) {
            const answer = await api.ask({ message: "셀을 합치면 왼쪽 위 칸 값만 남아요.", detail: `값이 있는 칸 ${filled.length}개의 값이 지워져요.`, buttons: ["합치기", "취소"], type: "warning" });
            if (answer !== 0) return null;
          }
          setSelection({ active: { row: range.top, col: range.left }, range, focus: sel.focus });
          return edit("merge", (b) => ops.mergeRange(b, target, range));
        }
        case "format:unmerge":
          return edit("unmerge", (b) => ops.unmergeRange(b, target, range));
        case "numfmt:more":
        case "numfmt:less":
          return format({ numFmt: adjustDecimals(look.numFmt, command.endsWith("more") ? 1 : -1) });
        case "rows:insertAbove":
        case "rows:insertBelow":
          return edit("rows", (b) => shiftCells(b, target, { axis: "row", at: command.endsWith("Above") ? range.top : range.bottom + 1, count: rowsCount }));
        case "cols:insertLeft":
        case "cols:insertRight":
          return edit("cols", (b) => shiftCells(b, target, { axis: "col", at: command.endsWith("Left") ? range.left : range.right + 1, count: colsCount }));
        case "rows:delete": {
          // 자동 필터로 거른 행은 남기고 보이는 행만 지운다 (엑셀과 같다)
          const done = edit("rows", (b) => deleteVisibleRows(b, target, range.top, range.bottom, shiftCells));
          if (done?.skipped) flash(`보이는 ${done.count}행을 지웠어요. 필터로 숨은 ${done.skipped}행은 남겼어요.`);
          return done;
        }
        case "cols:delete":
          return edit("cols", (b) => shiftCells(b, target, { axis: "col", at: range.left, count: -colsCount }));
        case "cols:width":
          return setDialog({ kind: "col", from: range.left, to: range.right, initial: target.colWidth(range.left) || target.meta.defaultColWidth });
        case "rows:height":
          return setDialog({ kind: "row", from: range.top, to: range.bottom, initial: target.rowHeight(range.top) || target.meta.defaultRowHeight });
        case "sort:dialog": {
          let area = range;
          if (rowsCount === 1 && colsCount === 1) {
            const used = target.usedRange();
            if (!used) return flash("정렬할 자료가 없어요.");
            area = used;
          }
          const header = ops.guessHeader(book, target, area);
          const headerNames = Array.from({ length: area.right - area.left + 1 }, (_, i) => {
            const shown = target.value(area.top, area.left + i);
            return shown === null || shown === undefined ? null : String(shown);
          });
          return setDialog({ kind: "sort", range: area, header, headerNames, activeCol: sel.active.col });
        }
        case "cols:autofit": {
          const result = current.runAi("set_column_width", { sheet: target.name, columns: `${toA1(0, range.left).replace(/\d+/, "")}:${toA1(0, range.right).replace(/\d+/, "")}`, width: "auto" }, {});
          return result;
        }
        case "sheet:add": {
          const created = edit("sheet", (b) => ops.addSheet(b, null, state.current.sheetIndex + 1));
          if (created) setSheetIndex(book.sheets.indexOf(created));
          return created;
        }
        case "sheet:rename":
          flash("아래 시트 탭을 두 번 눌러 이름을 바꿔요.");
          return null;
        case "sheet:delete": {
          const answer = await api.ask({ message: `'${target.name}' 시트를 지울까요?`, detail: "이 시트를 가리키던 수식은 #REF!가 돼요. Ctrl+Z로 되돌릴 수 있어요.", buttons: ["지우기", "취소"], type: "warning" });
          if (answer !== 0) return null;
          return edit("sheet", (b) => ops.deleteSheet(b, target));
        }
        case "sort:asc":
        case "sort:desc": {
          // 한 칸이면 쓰인 범위를, 범위를 골랐으면 그 범위를. 머리글은 늘 짐작한다 (엑셀과 같다)
          let area = range;
          if (rowsCount === 1 && colsCount === 1) {
            const used = target.usedRange();
            if (!used) return null;
            area = used;
          }
          const header = ops.guessHeader(book, target, area);
          const done = edit("sort", (b) => {
            const result = ops.sortRange(b, target, area, [{ col: sel.active.col, desc: command === "sort:desc" }], { header });
            // 걸러져 있었으면 다시 거른다
            reapplyFilters(b, target);
            return result;
          });
          // 머리글 짐작은 틀릴 수 있으니 무엇으로 보았는지 알리고 바로잡는 길을 적는다
          if (done && area.bottom > area.top) flash(header ? `첫 줄(${area.top + 1}행)을 머리글로 보고 정렬했어요. 아니면 Ctrl+Z 뒤 데이터 → 정렬…에서 바꿔요.` : "첫 줄도 함께 정렬했어요. 머리글이면 Ctrl+Z 뒤 데이터 → 정렬…에서 '첫 줄은 머리글'을 골라요.");
          return done;
        }
        case "filter:toggle": {
          if (filterHosts(book, target).some((host) => host.kind === "sheet")) {
            const done = edit("filter", (b) => removeAutoFilter(b, target));
            if (done) flash(done.shown ? `자동 필터를 껐어요. 숨겼던 행 ${done.shown}개를 다시 보여요.` : "자동 필터를 껐어요.");
            return done;
          }
          const table = filterAt(book, target, sel.active.row, sel.active.col);
          if (table) {
            flash(`표 '${table.name}'에는 머리글에 필터 단추가 이미 있어요.`);
            return null;
          }
          const done = edit("filter", (b) => setAutoFilter(b, target, rowsCount * colsCount === 1 ? { top: sel.active.row, left: sel.active.col, bottom: sel.active.row, right: sel.active.col } : range));
          if (done) flash(`자동 필터를 켰어요 (${rangeToA1(done.range)}). 머리글의 단추를 눌러 값을 골라요.`);
          return done;
        }
        case "filter:clear": {
          if (!filterHosts(book, target).length) return flash("이 시트에는 자동 필터가 없어요.");
          const done = edit("filter", (b) => clearFilters(b, target, null));
          return done && flash(done.shown ? `필터를 모두 지웠어요. 숨겼던 행 ${done.shown}개를 다시 보여요.` : "걸린 필터가 없어요.");
        }
        case "filter:reapply": {
          if (!filterHosts(book, target).length) return flash("이 시트에는 자동 필터가 없어요.");
          return edit("filter", (b) => reapplyFilters(b, target));
        }
        case "freeze:here":
          return edit("freeze", (b) => ops.setFreeze(b, target, sel.active.row, sel.active.col));
        case "freeze:row":
          return edit("freeze", (b) => ops.setFreeze(b, target, 1, 0));
        case "freeze:none":
          return edit("freeze", (b) => ops.setFreeze(b, target, 0, 0));
        case "zoom:in":
          return setZoom((z) => ZOOMS.find((step) => step > z) ?? z);
        case "zoom:out":
          return setZoom((z) => [...ZOOMS].reverse().find((step) => step < z) ?? z);
        case "zoom:reset":
          return setZoom(100);
        case "ai:log":
          return setAiOpen(true);
        case "help:shortcuts":
          // 웹판은 Ctrl+9·Ctrl+PgDn을 브라우저가 먼저 가져가므로 표에 대체 길을 함께 적는다
          return setDialog({ kind: "shortcuts" });
        default:
          if (command.startsWith("numfmt:")) return format({ numFmt: ops.NUMBER_FORMATS[command.slice(7)] || "General" });
          return null;
      }
    },
    [save, previewPrint, flash, edit, commitEdit, copy, paste, setZoom, borderColor, painter, menuClipboard, openChartDialog, setObjectSel]
  );

  // 화면 밖(도구 막대·메뉴)에서 온 명령: 마치면 키보드를 표로 돌려준다. 찾기·대화상자를 여는 명령은 그쪽에 둔다
  const uiCommand = useCallback(
    async (command, value) => {
      const result = await runCommand(command, value);
      if (!KEEP_FOCUS.has(command)) focusGrid();
      return result;
    },
    [runCommand, focusGrid]
  );

  useEffect(() => api.on("menu:command", (command) => uiCommand(command)), [uiCommand]);

  // ── AI 부탁 ──
  const addLog = useCallback((entry) => setAiLog((log) => [...log.slice(-199), { id: `${Date.now()}-${Math.random()}`, at: new Date(), ...entry }]), []);
  const markBusy = useCallback((label) => {
    setAiBusy({ label });
    clearTimeout(busyTimer.current);
    busyTimer.current = setTimeout(() => setAiBusy(null), 2500);
  }, []);

  const showChanged = useCallback((changed) => {
    if (!changed?.length) return;
    const { wb: book } = state.current;
    const stamp = Date.now();
    const items = changed.slice(0, 50).map((item, index) => ({ ...item, id: `${stamp}-${index}` }));
    setFlashes((list) => [...list, ...items]);
    setTimeout(() => setFlashes((list) => list.filter((item) => !items.includes(item))), 3200);
    const first = items[0];
    const index = book.sheets.indexOf(first.sheet);
    if (index >= 0) setSheetIndex(index);
    setSelection({ active: { row: first.range.top, col: first.range.left }, range: { ...first.range }, focus: { row: first.range.bottom, col: first.range.right } });
  }, []);

  useEffect(() => api.on("ai:activity", ({ method, command }) => markBusy(aiLabel(method, command))), [markBusy]);

  useEffect(
    () =>
      api.on("ai:request", async ({ id, method, params }) => {
        const { doc: current, sheet: target, name: title } = state.current;
        const label = aiLabel(method, params?.command);
        if (!current) {
          api.answerAi(id, { error: { message: "이 탭에는 아직 파일이 열려 있지 않아요.", code: "NO_DOC" } });
          return;
        }
        try {
          if (method === "read" || method === "apply") {
            if (method === "apply") {
              if (state.current.editing) commitEdit(null);
              markBusy(label);
            }
            const result = current.runAi(params.command, params.args || {}, { activeSheet: target, name: title, activeCell: state.current.selection.active });
            addLog({ kind: result.edited ? "edit" : "read", label, text: result.edited ? result.text : "" });
            if (result.edited) {
              if (result.sheet && !result.changed) setSheetIndex(current.wb.sheets.indexOf(result.sheet));
              showChanged(result.changed);
              if (result.object && result.changed?.[0]) {
                // 개체는 깜빡임만 넓게, 칸 선택은 왼쪽 위 칸 하나로
                const corner = { row: result.changed[0].range.top, col: result.changed[0].range.left };
                setSelection({ active: corner, range: { top: corner.row, left: corner.col, bottom: corner.row, right: corner.col }, focus: corner });
                setObjectSel(result.object);
              }
            }
            api.answerAi(id, { result: { text: result.text } });
          } else if (method === "save") {
            const result = await save({ target: params.path || null, quiet: true });
            if (!result) throw new Error("저장을 취소했어요.");
            if (result.error) throw new Error(result.error);
            addLog({ kind: "edit", label: "저장", text: result.filePath });
            const losses = /\.(csv|tsv)$/i.test(result.filePath) ? current.csvLosses() : [];
            api.answerAi(id, { result: { path: result.filePath, note: losses.length ? `CSV라 ${losses.join(", ")}은(는) 저장되지 않았어요` : "" } });
          } else if (method === "undo") {
            const count = current.undo(params.steps || 1);
            addLog({ kind: "edit", label: "되돌리기", text: `${count}번 되돌렸어요.` });
            api.answerAi(id, { result: { count } });
          } else if (method === "select") {
            const index = current.wb.sheets.findIndex((item) => item.name.toLowerCase() === String(params.sheet).toLowerCase());
            if (index < 0) throw new Error(`'${params.sheet}' 시트가 없어요.`);
            setSheetIndex(index);
            api.answerAi(id, { result: { sheet: current.wb.sheets[index].name } });
          } else api.answerAi(id, { error: { message: `알 수 없는 부탁: ${method}`, code: "METHOD" } });
        } catch (error) {
          addLog({ kind: method === "read" ? "read" : "edit", label, text: errorText(error), error: true });
          api.answerAi(id, errorPayload(error));
        }
      }),
    [addLog, markBusy, save, commitEdit, showChanged, setObjectSel]
  );

  // ── 끌어다 놓기 ──
  useEffect(() => {
    const onDragOver = (event) => {
      if (event.dataTransfer?.types?.includes("Files")) event.preventDefault();
    };
    const onDrop = (event) => {
      if (event.defaultPrevented) return;
      const paths = [...(event.dataTransfer?.files || [])].map((file) => api.pathForFile(file)).filter((item) => /\.(xlsx|xlsm|csv|tsv|xls|xlsb)$/i.test(item));
      if (!paths.length) return;
      event.preventDefault();
      api.openPaths(paths);
    };
    window.addEventListener("dragover", onDragOver);
    window.addEventListener("drop", onDrop);
    return () => {
      window.removeEventListener("dragover", onDragOver);
      window.removeEventListener("drop", onDrop);
    };
  }, []);

  const newDocument = useCallback(async () => {
    const here = await api.newDocument();
    if (here) setup({ newDocument: true, name: "새 시트", recentFiles, zoom, aiConnected, aiFolders });
  }, [setup, recentFiles, zoom, aiConnected, aiFolders]);

  // ── 찾기 ──
  const onFind = useCallback((query, options, step) => {
    const { wb: book, sheet: target, selection: sel } = state.current;
    const found = findCells(book, query, { sheet: options.allSheets ? null : target, matchCase: options.matchCase, wholeCell: options.wholeCell, limit: 5000 });
    if (!found.length) return "없음";
    const order = (item) => [book.sheets.indexOf(item.sheet), item.row, item.col];
    const here = [book.sheets.indexOf(target), sel.active.row, sel.active.col];
    const compare = (a, b) => a[0] - b[0] || a[1] - b[1] || a[2] - b[2];
    let index = step > 0 ? found.findIndex((item) => compare(order(item), here) > 0) : [...found].reverse().findIndex((item) => compare(order(item), here) < 0);
    if (step < 0 && index >= 0) index = found.length - 1 - index;
    if (index < 0) index = step > 0 ? 0 : found.length - 1;
    const hit = found[index];
    setSheetIndex(book.sheets.indexOf(hit.sheet));
    setSelection({ active: { row: hit.row, col: hit.col }, range: { top: hit.row, left: hit.col, bottom: hit.row, right: hit.col }, focus: { row: hit.row, col: hit.col } });
    return `${index + 1}/${found.length}${found.length >= 5000 ? "+" : ""}`;
  }, []);

  const onReplace = useCallback(
    (query, replacement, options, all) => {
      const { wb: book, sheet: target, selection: sel } = state.current;
      if (!query) return "";
      const found = findCells(book, query, { sheet: options.allSheets ? null : target, matchCase: options.matchCase, wholeCell: options.wholeCell, inFormulas: false, limit: 100000 }).filter(
        (item) => item.sheet.cells.get(cellKey(item.row, item.col))?.f === null && typeof item.sheet.value(item.row, item.col) === "string"
      );
      const targets = all ? found : found.filter((item) => item.sheet === target && item.row === sel.active.row && item.col === sel.active.col).slice(0, 1);
      if (!targets.length) return all ? "바꿀 글 칸이 없어요" : "지금 칸이 찾은 칸이 아니에요";
      const pattern = new RegExp(query.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), options.matchCase ? "g" : "gi");
      edit("replace", (b) => {
        for (const item of targets) {
          const text = item.sheet.value(item.row, item.col);
          ops.writeValues(b, item.sheet, item.row, item.col, [[options.wholeCell ? replacement : text.replace(pattern, () => replacement)]]);
        }
      });
      if (!all) onFind(query, options, 1);
      return `${targets.length}곳을 바꿨어요`;
    },
    [edit, onFind]
  );

  // ── 오른쪽 단추 메뉴 ──
  /** 글 편집 메뉴 (잘라내기·복사·붙여넣기): 칸을 고치는 중·수식 입력줄·대화상자의 입력 칸 */
  const openTextMenu = useCallback((el, x, y) => {
    if (!el) return;
    let selected = false;
    try {
      selected = el.selectionStart !== el.selectionEnd;
    } catch {
      // 숫자 칸은 고른 자리를 알 수 없다
      selected = true;
    }
    setMenu({
      x,
      y,
      text: el,
      items: [
        { label: "잘라내기", command: "text:cut", hint: "Ctrl+X", disabled: !selected },
        { label: "복사", command: "text:copy", hint: "Ctrl+C", disabled: !selected },
        { label: "붙여넣기", command: "text:paste", hint: "Ctrl+V" },
      ],
    });
  }, []);

  const onContextMenu = useCallback((x, y, area, objectId) => {
    if (area === "editing") {
      const editing = live.current.editing;
      openTextMenu(document.querySelector(editing?.source === "bar" ? ".formula-input" : ".grid .cell-editor"), x, y);
      return;
    }
    if (area === "object") {
      const { wb: book, sheet: target } = state.current;
      const item = book && target ? sheetObjects(book, target).find((entry) => entry.id === objectId) : null;
      const items = [];
      if (item?.kind === "chart") items.push({ label: "차트 고치기…", command: "object:edit" }, "-");
      items.push(
        { label: "맨 앞으로 가져오기", command: "object:front" },
        { label: "앞으로 가져오기", command: "object:forward" },
        { label: "뒤로 보내기", command: "object:backward" },
        { label: "맨 뒤로 보내기", command: "object:back" },
        "-",
        { label: item?.kind === "chart" ? "차트 지우기" : "그림 지우기", command: "object:delete" }
      );
      setMenu({ x, y, items });
      return;
    }
    const clipItems = [
      { label: "잘라내기", command: "menu:cut", hint: "Ctrl+X" },
      { label: "복사", command: "menu:copy", hint: "Ctrl+C" },
      { label: "붙여넣기", command: "menu:paste", hint: "Ctrl+V" },
      { label: "값만 붙여넣기", command: "paste:values", hint: "Ctrl+Shift+V" },
      { label: "모양만 붙여넣기", command: "paste:formats" },
      { label: "행열 바꿔 붙여넣기", command: "paste:transpose" },
    ];
    const cellItems = [
      ...clipItems,
      "-",
      { label: "위에 행 넣기", command: "rows:insertAbove" },
      { label: "왼쪽에 열 넣기", command: "cols:insertLeft" },
      { label: "행 지우기", command: "rows:delete" },
      { label: "열 지우기", command: "cols:delete" },
      "-",
      { label: "내용 지우기", command: "edit:clear" },
      { label: "모양 지우기", command: "format:clear" },
      "-",
      { label: "오름차순 정렬", command: "sort:asc" },
      { label: "내림차순 정렬", command: "sort:desc" },
      { label: "정렬…", command: "sort:dialog" },
      { label: "자동 필터 켜기·끄기", command: "filter:toggle", hint: "Ctrl+Shift+L" },
    ];
    const colItems = [
      ...clipItems,
      "-",
      { label: "왼쪽에 열 넣기", command: "cols:insertLeft" },
      { label: "오른쪽에 열 넣기", command: "cols:insertRight" },
      { label: "열 지우기", command: "cols:delete" },
      "-",
      { label: "열 너비…", command: "cols:width" },
      { label: "너비를 내용에 맞추기", command: "cols:autofit" },
      "-",
      { label: "열 숨기기", command: "cols:hide" },
      { label: "열 숨기기 취소", command: "cols:unhide" },
    ];
    const rowItems = [
      ...clipItems,
      "-",
      { label: "위에 행 넣기", command: "rows:insertAbove" },
      { label: "아래에 행 넣기", command: "rows:insertBelow" },
      { label: "행 지우기", command: "rows:delete" },
      "-",
      { label: "행 높이…", command: "rows:height" },
      "-",
      { label: "행 숨기기", command: "rows:hide", hint: "Ctrl+9" },
      { label: "행 숨기기 취소", command: "rows:unhide", hint: "Ctrl+Shift+9" },
    ];
    setMenu({ x, y, items: area === "colhead" ? colItems : area === "rowhead" ? rowItems : cellItems });
  }, []);

  /**
   * 글 편집 메뉴(칸을 고치는 중·수식 입력줄·대화상자의 입력 칸을 오른쪽 클릭): 그 글 상자의 고른 글·커서 자리에 한다.
   * 데스크톱은 앱이 초점 있는 글 상자에 잘라내기·복사·붙여넣기를 보내고, 웹판은 execCommand·클립보드 API로.
   */
  const textClipboard = useCallback(
    async (action, el) => {
      if (!el?.isConnected) return;
      el.focus({ preventScroll: true });
      if (api.clipboard) {
        api.clipboard(action);
        return;
      }
      if (action !== "paste") {
        document.execCommand(action);
        return;
      }
      try {
        const text = await navigator.clipboard.readText();
        // 숫자 칸(type=number)은 커서 자리를 알 수 없어 끝에 붙인다
        let start = el.value.length;
        let end = start;
        try {
          if (typeof el.selectionStart === "number") [start, end] = [el.selectionStart, el.selectionEnd];
        } catch {
          // 커서 자리를 주지 않는 입력 칸
        }
        const next = `${el.value.slice(0, start)}${text}${el.value.slice(end)}`;
        // React가 바뀐 글을 받도록 원래 value 설정자로 넣고 input 이벤트를 보낸다
        Object.getOwnPropertyDescriptor(Object.getPrototypeOf(el), "value").set.call(el, next);
        el.dispatchEvent(new Event("input", { bubbles: true }));
        try {
          el.setSelectionRange(start + text.length, start + text.length);
        } catch {
          // 숫자 칸
        }
      } catch {
        flash("이 브라우저는 메뉴로 붙여넣기를 막아요. Ctrl+V로 붙여 넣어 주세요.", "error");
      }
    },
    [flash]
  );

  useEffect(() => {
    const onContext = (event) => {
      if (event.defaultPrevented) return;
      const el = event.target;
      if (!(el instanceof HTMLTextAreaElement || (el instanceof HTMLInputElement && /^(text|search|number|)$/.test(el.type)))) return;
      // 칸 글 상자는 고치는 중일 때만 (아니면 표가 칸 메뉴를 띄운다)
      if (el.classList.contains("cell-editor") && !live.current.editing) return;
      event.preventDefault();
      openTextMenu(el, event.clientX, event.clientY);
    };
    window.addEventListener("contextmenu", onContext);
    return () => window.removeEventListener("contextmenu", onContext);
  }, []);

  const onMenuCommand = useCallback(
    async (command) => {
      if (command.startsWith("text:")) {
        await textClipboard(command.slice(5), menu?.text);
        return;
      }
      await runCommand(command);
      focusGrid();
    },
    [runCommand, focusGrid, textClipboard, menu]
  );

  // ── 보이는 것 ──
  const address = useMemo(() => {
    const { range, active } = selection;
    if (range.top === range.bottom && range.left === range.right) return toA1(active.row, active.col);
    return rangeToA1(range);
  }, [selection]);

  const look = sheet && wb ? wb.styles.look(ops.styleFor(sheet, selection.active.row, selection.active.col)) : null;
  // eslint-disable-next-line react-hooks/exhaustive-deps
  const barText = useMemo(() => (sheet ? activeEditText() : ""), [sheet, selection, serial, activeEditText]);

  // 자동 필터로 거르고 있으면 상태 줄에 "필터: 10행 중 3행 보임"
  const filterStatus = useMemo(() => {
    if (!sheet || chartSheet) return null;
    for (const host of filterHosts(wb, sheet)) {
      const total = host.range.bottom - host.range.top;
      let hidden = 0;
      for (let row = host.range.top + 1; row <= host.range.bottom; row += 1) if (sheet.rowHidden(row)) hidden += 1;
      if (hidden) return `필터: ${total.toLocaleString("ko-KR")}행 중 ${(total - hidden).toLocaleString("ko-KR")}행 보임`;
    }
    return null;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [wb, sheet, chartSheet, serial]);

  const stats = useMemo(() => {
    if (!sheet) return null;
    const range = clampRange(sheet, selection.range, selection.active);
    const size = (range.bottom - range.top + 1) * (range.right - range.left + 1);
    if (size < 2 || size > 300000) return null;
    let count = 0;
    let numbers = 0;
    let sum = 0;
    for (const cell of sheet.cells.values()) {
      if (cell.row < range.top || cell.row > range.bottom || cell.col < range.left || cell.col > range.right) continue;
      const value = sheet.value(cell.row, cell.col);
      if (value === null || value === "") continue;
      count += 1;
      if (typeof value === "number") {
        numbers += 1;
        sum += value;
      }
    }
    if (!count) return null;
    const show = (value) => Number(value.toPrecision(12)).toLocaleString("ko-KR", { maximumFractionDigits: 6 });
    return numbers ? `평균 ${show(sum / numbers)} · 개수 ${count} · 합계 ${show(sum)}` : `개수 ${count}`;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [sheet, selection, serial]);

  const goto = useCallback(
    (text) => {
      const parsed = parseSheetRef(text);
      if (!parsed) {
        flash(`주소를 읽을 수 없어요: ${text}`, "error");
        return;
      }
      if (parsed.sheet) {
        const index = wb.sheets.findIndex((item) => item.name.toLowerCase() === parsed.sheet.toLowerCase());
        if (index >= 0) setSheetIndex(index);
      }
      const { range } = parsed;
      setSelection({ active: { row: range.top, col: range.left }, range, focus: { row: range.bottom, col: range.right } });
      // 이름 상자에서 옮겨 가면 바로 칠 수 있게 (엑셀과 같다)
      focusGrid(true);
    },
    [wb, flash, focusGrid]
  );

  if (mode === "loading") return <div className="app-loading">불러오는 중…</div>;

  if (mode === "start") {
    return (
      <div className="app is-start">
        <StartScreen
          recentFiles={recentFiles}
          onNew={newDocument}
          onOpen={() => api.openDialog()}
          onOpenPath={(item) => api.openPaths([item])}
          aiConnected={aiConnected}
          onAi={() => setAiOpen(true)}
        />
        {aiOpen && (
          <div className="start-ai">
            <AiPanel connected={aiConnected} folders={aiFolders} log={aiLog} onClose={() => setAiOpen(false)} onConnect={(action) => api.menu(action)} onUndo={() => {}} />
          </div>
        )}
        {dialog?.kind === "shortcuts" && <ShortcutsDialog web={!!api.web} mod={api.platform === "darwin" ? "Cmd" : "Ctrl"} onClose={() => { setDialog(null); focusGrid(); }} />}
        {notice && (
          <div className={`notice is-${notice.kind}`} role="status">
            {notice.message}
          </div>
        )}
      </div>
    );
  }

  return (
    <div className={`app${aiOpen ? " with-ai" : ""}`}>
      <Toolbar look={look} filterOn={!!sheet && filterHosts(wb, sheet).some((host) => host.kind === "sheet")} canUndo={doc.canUndo} canRedo={doc.canRedo} aiOpen={aiOpen} aiBusy={!!aiBusy} aiConnected={aiConnected} onToggleAi={() => setAiOpen((open) => !open)} onCommand={uiCommand} borderColor={borderColor} painting={!!painter} />
      <FormulaBar address={address} text={barText} editing={editing} onStartEdit={startEdit} onEditText={(text) => setEditing((current) => (current ? { ...current, text, point: null } : current))} onCommit={commitEdit} onCancel={cancelEdit} onGoto={goto} />
      <div className="main">
        <div className="doc-area">
          {findOpen && <FindBar replace={findOpen === "replace"} onFind={onFind} onReplace={onReplace} onClose={() => setFindOpen(null)} />}
          {aiBusy && (
            <div className="ai-pill" role="status">
              <span className="ai-pill-dot" aria-hidden="true" />
              AI가 {aiBusy.label} 중
            </div>
          )}
          {chartSheet && <ChartSheetView wb={wb} sheet={chartSheet} serial={serial} />}
          {sheet && !chartSheet && (
            <Grid
              doc={doc}
              sheet={sheet}
              serial={serial}
              zoom={zoom}
              live={live}
              selection={selection}
              onSelect={(next) => {
                if (state.current.editing) commitEdit(null);
                setSelection(next);
              }}
              editing={editing}
              onStartEdit={startEdit}
              onEditText={(text) => setEditing((current) => (current ? { ...current, text, point: null } : current))}
              onCommit={commitEdit}
              onCancel={cancelEdit}
              onCommand={runCommand}
              onPoint={({ text, point }) => {
                // 새 글을 바로 화면에 넣고 커서를 넣은 참조 뒤로 옮긴다 (칸 글 상자나 수식 입력줄).
                // 다음 화면 갱신까지 미루면 느린 기계에서 그사이 친 글자("+") 앞으로 커서를 되돌려 ← 가리키기가 빗나갔다.
                flushSync(() => setEditing((current) => (current ? { ...current, text, point } : current)));
                const el = document.activeElement;
                if (el && typeof el.setSelectionRange === "function") el.setSelectionRange(point.end, point.end);
              }}
              onResizeCol={(from, to, px) => edit("width", (b) => ops.setColumnWidth(b, sheet, from, to, pxToWidth(px)))}
              onResizeRow={(from, to, px) => edit("height", (b) => ops.setRowHeight(b, sheet, from, to, (px * 72) / 96))}
              onContextMenu={onContextMenu}
              flashes={flashes}
              copied={copied && copied.sheet === sheet ? copied.range : null}
              painting={!!painter}
              onSelectEnd={() => {
                if (!painter) return;
                const { selection: sel } = state.current;
                let target = clampRange(sheet, sel.range, sel.active);
                // 한 칸만 누르면 복사한 모양 크기만큼
                if (target.top === target.bottom && target.left === target.right) target = { ...target, bottom: target.top + painter.styles.length - 1, right: target.left + painter.styles[0].length - 1 };
                setPainter(null);
                edit("format", (b) => ops.applyFormats(b, sheet, target, painter.styles));
              }}
              onZoom={(step) => setZoom((z) => (step > 0 ? ZOOMS.find((item) => item > z) : [...ZOOMS].reverse().find((item) => item < z)) ?? z)}
              onFill={(source, target, options) => {
                if (state.current.editing) commitEdit(null);
                // 자동 필터로 거른 행은 채우지 않는다 (Ctrl+D와 같다)
                const span = { top: Math.min(source.top, target.top), left: Math.min(source.left, target.left), bottom: Math.max(source.bottom, target.bottom), right: Math.max(source.right, target.right) };
                const parts = visibleRowSegments(wb, sheet, span);
                const skipRows = new Set();
                for (let row = span.top; row <= span.bottom; row += 1) if (!parts.some((part) => row >= part.top && row <= part.bottom)) skipRows.add(row);
                const done = edit("fill", (b) => ops.autoFill(b, sheet, source, target, { ...options, skipRows }));
                if (done) setSelection((current) => ({ ...current, range: { ...target }, focus: { row: target.bottom, col: target.right } }));
              }}
              onFilterMenu={(request) => {
                if (state.current.editing) commitEdit(null);
                setFilterMenu(request);
              }}
              selectedObject={objectSel}
              onObjectSelect={setObjectSel}
              onObjectChange={(id, rect, points) => edit("move", (b) => setObjectRect(b, sheet, id, rect, points))}
              onObjectNudge={(id, dx, dy) => {
                const item = sheetObjects(wb, sheet).find((entry) => entry.id === id);
                if (!item) return;
                const rect = anchorRect(sheet, item);
                edit("move", (b) => setObjectRect(b, sheet, id, { ...rect, x: Math.max(0, rect.x + dx), y: Math.max(0, rect.y + dy) }));
              }}
              onObjectOpen={(id) => {
                const item = sheetObjects(wb, sheet).find((entry) => entry.id === id);
                if (item?.kind === "chart") openChartDialog(id);
              }}
              onObjectDelete={(id) => {
                setObjectSel(null);
                edit("delete", (b) => deleteObject(b, sheet, id));
              }}
              onDropImages={(files, cell) => insertImages.current(files, cell)}
            />
          )}
          <SheetTabs
            sheets={sheets}
            active={chartSheet ? sheetIndex : sheets.indexOf(sheet)}
            onSelect={(index) => {
              if (state.current.editing) commitEdit(null);
              setSheetIndex(index);
              setSelection(FIRST);
              focusGrid();
            }}
            onAdd={() => uiCommand("sheet:add")}
            onRename={(index, next) => edit("rename", (b) => ops.renameSheet(b, b.sheets[index], next))}
            onDone={focusGrid}
            onMenu={(index, x, y) => {
              setSheetIndex(index);
              setMenu({ x, y, items: [{ label: "시트 추가", command: "sheet:add" }, { label: "이름 바꾸기", command: "sheet:rename" }, { label: "시트 지우기", command: "sheet:delete" }] });
            }}
          />
          {notice && (
            <div className={`notice is-${notice.kind}`} role="status">
              {notice.message}
            </div>
          )}
        </div>
        {aiOpen && <AiPanel connected={aiConnected} folders={aiFolders} log={aiLog} onClose={() => setAiOpen(false)} onConnect={(action) => api.menu(action)} onUndo={() => doc.undo(1)} />}
      </div>
      <footer className="statusbar">
        <span className="status-path" title={filePath || name}>
          {filePath || name || "새 시트"}
        </span>
        {doc.dirty && <span className="status-dirty">고친 내용 있음</span>}
        {wb.kind === "xlsm" && <span className="status-note">매크로는 실행하지 않아요</span>}
        {filterStatus && <span className="status-note">{filterStatus}</span>}
        <span className="status-spacer" />
        {stats && <span className="status-stats">{stats}</span>}
        {aiBusy ? (
          <span className="status-ai is-busy">
            <Icon name="sparkles" size="14px" />
            AI 작업 중
          </span>
        ) : aiConnected ? (
          <span className="status-ai">
            <Icon name="sparkles" size="14px" />
            AI 연결됨
          </span>
        ) : null}
        <button type="button" className="status-zoom" onClick={() => runCommand("zoom:reset")} title="100%로 (Ctrl+0)">
          {zoom}%
        </button>
      </footer>
      {dialog?.kind === "shortcuts" && <ShortcutsDialog web={!!api.web} mod={api.platform === "darwin" ? "Cmd" : "Ctrl"} onClose={() => { setDialog(null); focusGrid(); }} />}
      {dialog && sheet && (dialog.kind === "col" || dialog.kind === "row") && (
        <SizeDialog
          kind={dialog.kind}
          initial={dialog.initial}
          label={dialog.kind === "col" ? (dialog.from === dialog.to ? `${rangeToA1({ top: 0, left: dialog.from, bottom: 0, right: dialog.from }).replace(/\d+/g, "")}열` : `${rangeToA1({ top: 0, left: dialog.from, bottom: 0, right: dialog.to }).replace(/\d+/g, "")}열`) : dialog.from === dialog.to ? `${dialog.from + 1}행` : `${dialog.from + 1}~${dialog.to + 1}행`}
          onClose={() => {
            setDialog(null);
            focusGrid();
          }}
          onApply={(value) => {
            setDialog(null);
            if (dialog.kind === "col") edit("width", (b) => ops.setColumnWidth(b, sheet, dialog.from, dialog.to, value));
            else edit("height", (b) => ops.setRowHeight(b, sheet, dialog.from, dialog.to, value));
            focusGrid();
          }}
        />
      )}
      {dialog && sheet && dialog.kind === "sort" && (
        <SortDialog
          range={dialog.range}
          header={dialog.header}
          headerNames={dialog.headerNames}
          activeCol={dialog.activeCol}
          onClose={() => {
            setDialog(null);
            focusGrid();
          }}
          onApply={({ header, keys }) => {
            setDialog(null);
            edit("sort", (b) => {
              const result = ops.sortRange(b, sheet, dialog.range, keys, { header });
              reapplyFilters(b, sheet);
              return result;
            });
            focusGrid();
          }}
        />
      )}
      {menu && (
        <ContextMenu
          x={menu.x}
          y={menu.y}
          items={menu.items}
          onCommand={onMenuCommand}
          onClose={() => {
            const text = menu.text;
            setMenu(null);
            // 글 편집 메뉴면 그 글 상자로, 아니면 표로
            if (text?.isConnected) requestAnimationFrame(() => text.focus({ preventScroll: true }));
            else focusGrid();
          }}
        />
      )}
      {filterMenu && sheet && (
        <FilterMenu
          key={`${filterMenu.hostId}|${filterMenu.col}|${serial}`}
          wb={wb}
          sheet={sheet}
          hostId={filterMenu.hostId}
          col={filterMenu.col}
          x={filterMenu.x}
          y={filterMenu.y}
          onClose={() => setFilterMenu(null)}
          onApply={(criteria) => {
            setFilterMenu(null);
            const done = edit("filter", (b) => setColumnFilter(b, sheet, filterMenu.hostId, filterMenu.col, criteria));
            if (done) flash(criteria ? `${done.hidden}개 행을 걸렀어요.` : "이 열 필터를 지웠어요.");
          }}
          onSort={(desc) => {
            setFilterMenu(null);
            edit("sort", (b) => sortFilterRange(b, sheet, filterMenu.hostId, filterMenu.col, desc, ops.sortRange));
          }}
        />
      )}
      {chartDialog && <ChartDialog key={chartDialog.id || "new"} mode={chartDialog.mode} initial={chartDialog.initial} onApply={applyChart} onClose={() => setChartDialog(null)} />}
      {printing && sheet && <PrintView wb={wb} sheet={sheet} chartSheet={chartSheet} />}
    </div>
  );
};

export default App;
