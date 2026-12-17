// 표 화면. 화면에 보이는 칸만 그린다(가상 스크롤). 틀 고정이 있으면 네 칸(고정 모서리·위·왼쪽·나머지)으로 나눠 그린다.
//
// 키보드는 활성 칸 자리에 늘 있는 글 상자(textarea) 하나로 받는다. 편집 중이 아니면 보이지 않을 뿐 초점은 그 상자에 있어서,
// 한글 입력기(조합)도 바로 칸 편집으로 이어진다. 편집 상태(editing)와 선택(selection)은 App이 들고, 여기서는 그리기와 입력만 한다.
import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import { cellKey } from "../../xlsx/workbook.js";
import { colToName } from "../../xlsx/formula/refs.js";
import { displayOf } from "../../xlsx/read.js";
import { sheetPictures } from "../../xlsx/drawings.js";
import { filterHosts, readFilter } from "../../xlsx/filter.js";
import { conditionalStyles } from "../../xlsx/condformat.js";
import { CfBar, CfIcon, conditionalText, withConditional } from "../lib/cfIcons.jsx";
import { canPoint, cycleReference, insertPoint } from "../lib/pointRef.js";
import { acceptFunction, formulaContext, isKnownFunction, signatureParts, suggestFunctions } from "../lib/formulaHelp.js";
import { HEADER_H, HEADER_W, MAX_COLS, MAX_ROWS, autoRowHeights, indexAt, lookStyle, sheetAxes } from "./geometry.js";
import { PictureBox, pictureRect, pointFromPx } from "../lib/pictures.jsx";
import { anchorRect, cellPointAt, sheetObjects } from "../../xlsx/objects.js";
import { sheetCharts } from "../../xlsx/charts.js";
import { ChartBox } from "../lib/charts.jsx";

const OVERSCAN = 2;

const intersect = (a, b) => {
  const top = Math.max(a.top, b.top);
  const left = Math.max(a.left, b.left);
  const bottom = Math.min(a.bottom, b.bottom);
  const right = Math.min(a.right, b.right);
  return top <= bottom && left <= right ? { top, left, bottom, right } : null;
};

/** 데이터 끝까지 건너뛰기 (Ctrl+방향키). 숨은 행·열은 없는 것처럼 건너뛴다 (엑셀과 같다) */
const jump = (sheet, row, col, dr, dc, limits) => {
  const filled = (r, c) => {
    const value = sheet.value(r, c);
    return value !== null && value !== "" && value !== undefined;
  };
  const inside = (r, c) => r >= 0 && c >= 0 && r < limits.rows && c < limits.cols;
  const next = (r, c) => {
    let nr = r + dr;
    let nc = c + dc;
    while (inside(nr, nc) && ((dr && sheet.rowHidden(nr)) || (dc && sheet.colHidden(nc)))) {
      nr += dr;
      nc += dc;
    }
    return inside(nr, nc) ? { row: nr, col: nc } : null;
  };
  let at = { row, col };
  let ahead = next(row, col);
  if (!ahead) return at;
  if (filled(row, col) && filled(ahead.row, ahead.col)) {
    while (ahead && filled(ahead.row, ahead.col)) {
      at = ahead;
      ahead = next(at.row, at.col);
    }
    return at;
  }
  at = ahead;
  while (!filled(at.row, at.col)) {
    const step = next(at.row, at.col);
    if (!step) return at;
    at = step;
  }
  return at;
};

// live: App이 들고 있는 최신 선택·편집 상태 ({ current: { selection, editing } }). 키를 빠르게 연달아 누르면(누르고 있으면)
// 화면을 다시 그리기 전에 다음 키가 오므로, 키 처리는 props가 아니라 이 최신 값을 본다.
// 그림·차트: selectedObject(개체 id)를 고르면 틀과 손잡이를 그리고, 끌면 onObjectChange(id, 100% 기준 상자, 칸 자리)로 알린다.
const Grid = ({ doc, sheet, serial, zoom, live, selection, onSelect, editing, onStartEdit, onEditText, onCommit, onCancel, onCommand, onResizeCol, onResizeRow, onContextMenu, flashes, onZoom, onFilterMenu, onFill, onPoint, copied = null, painting = false, onSelectEnd, selectedObject = null, onObjectSelect, onObjectChange, onObjectOpen, onObjectDelete, onObjectNudge, onDropImages }) => {
  const wb = doc.wb;
  const rootRef = useRef(null);
  const bodyRef = useRef(null);
  const inputRef = useRef(null);
  // 글 상자는 활성 칸이 틀 고정 구역을 넘나들면 다시 만들어진다. 그때 키보드 초점을 이어받는다
  const hadFocus = useRef(false);
  const attachInput = useCallback((el) => {
    inputRef.current = el;
    if (el && hadFocus.current && document.activeElement !== el && !document.activeElement?.closest?.(".formula-bar, .findbar, .toolbar, .sheet-tabs")) {
      el.focus({ preventScroll: true });
    }
  }, []);
  const [size, setSize] = useState({ width: 800, height: 600 });
  const [scroll, setScroll] = useState({ x: 0, y: 0 });
  const [extent, setExtent] = useState({ rows: 200, cols: 30 });
  const [resizing, setResizing] = useState(null);
  // 끌어서 채우기: 끄는 동안 채울 범위 (점선)
  const [fillPreview, setFillPreview] = useState(null);
  const dragRef = useRef(null);
  // Tab으로 옆 칸에 옮겨 가며 칠 때 처음 칸 (Enter를 누르면 다음 줄의 그 열로 간다)
  const tabStart = useRef(null);
  // 수식 도움말: 칸 글 상자의 커서 자리, 목록에서 고른 줄, Esc로 닫은 자리
  const [caret, setCaret] = useState(0);
  const [picked, setPicked] = useState(0);
  const [dismissed, setDismissed] = useState(null);
  const [helpBox, setHelpBox] = useState(null);
  // 함수 이름 목록은 글을 쳤을 때만 띄운다 (방향키·Home·마우스로 커서만 옮기면 닫는다)
  const [typedName, setTypedName] = useState(false);

  // 시트가 바뀌면 처음 자리로
  useEffect(() => {
    const used = sheet.usedRange({ withStyles: true });
    setExtent({ rows: Math.min(MAX_ROWS, Math.max(200, (used?.bottom ?? 0) + 100)), cols: Math.min(MAX_COLS, Math.max(30, (used?.right ?? 0) + 10)) });
    if (bodyRef.current) {
      bodyRef.current.scrollTop = 0;
      bodyRef.current.scrollLeft = 0;
    }
    setScroll({ x: 0, y: 0 });
  }, [sheet]);

  // 데이터가 늘면 그릴 범위도 늘린다 (그림·차트가 놓인 곳까지)
  useEffect(() => {
    let used = sheet.usedRange({ withStyles: true });
    for (const item of sheetObjects(wb, sheet)) {
      const rect = anchorRect(sheet, item);
      const end = cellPointAt(sheet, rect.x + rect.width, rect.y + rect.height);
      used = used ? { ...used, bottom: Math.max(used.bottom, end.row), right: Math.max(used.right, end.col) } : { top: 0, left: 0, bottom: end.row, right: end.col };
    }
    if (!used) return;
    setExtent((current) =>
      used.bottom + 50 > current.rows || used.right + 5 > current.cols
        ? { rows: Math.min(MAX_ROWS, Math.max(current.rows, used.bottom + 100)), cols: Math.min(MAX_COLS, Math.max(current.cols, used.right + 10)) }
        : current
    );
  }, [sheet, serial]);

  useLayoutEffect(() => {
    const el = rootRef.current;
    const observer = new ResizeObserver(() => setSize({ width: el.clientWidth, height: el.clientHeight }));
    observer.observe(el);
    setSize({ width: el.clientWidth, height: el.clientHeight });
    return () => observer.disconnect();
  }, []);

  const meta = sheet.meta;
  const autoRows = useMemo(
    () =>
      autoRowHeights(sheet, (cell) => {
        const shown = displayOf(wb, sheet, cell.row, cell.col);
        return { text: shown.text, look: shown.look };
      }),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [sheet, meta, serial]
  );
  const { colStarts, rowStarts } = useMemo(() => sheetAxes(sheet, extent.rows, extent.cols, zoom, autoRows), [sheet, meta, extent, zoom, autoRows]);
  // 그림(도장 등): 행·열을 넣고 지우면 자리가 바뀌므로 고칠 때마다 다시 읽는다
  // eslint-disable-next-line react-hooks/exhaustive-deps
  const pictures = useMemo(() => sheetPictures(wb, sheet), [wb, sheet, serial]);
  // 차트: 값을 고치면 다시 그린다 (차트 파트는 읽기만 한다)
  // eslint-disable-next-line react-hooks/exhaustive-deps
  const charts = useMemo(() => sheetCharts(wb, sheet), [wb, sheet, serial]);
  const drawn = useMemo(
    () => [...pictures.map((item, index) => ({ kind: "picture", item, index })), ...charts.map((item, index) => ({ kind: "chart", item, index }))].sort((a, b) => (a.item.order || 0) - (b.item.order || 0)),
    [pictures, charts]
  );
  // 고를 수 있는 개체 (그림판에 바로 놓인 그림·차트·묶음)
  // eslint-disable-next-line react-hooks/exhaustive-deps
  const objects = useMemo(() => sheetObjects(wb, sheet).filter((item) => ["picture", "chart", "group"].includes(item.kind)), [wb, sheet, serial]);
  const objectRef = useRef(null);
  objectRef.current = selectedObject && objects.some((item) => item.id === selectedObject) ? selectedObject : null;
  // 끄는 동안의 개체 상자 (확대 반영 시트 px)
  const [objectDrag, setObjectDrag] = useState(null);
  const [dropping, setDropping] = useState(false);
  // 자동 필터: 머리글 칸의 단추와 거른 행 번호 (시트 필터·표 필터)
  // eslint-disable-next-line react-hooks/exhaustive-deps
  const filters = useMemo(() => filterHosts(wb, sheet).map((host) => ({ ...host, columns: readFilter(wb, sheet, host).columns })), [wb, sheet, serial]);
  const filteredRanges = filters.filter((host) => [...host.columns.values()].some((item) => item.kind !== "none")).map((host) => host.range);
  // 조건부 서식: 칸마다 덧입힐 모양 (그릴 범위까지만 계산한다)
  const cfStyles = useMemo(() => {
    try {
      return conditionalStyles(wb, sheet, { limit: { bottom: extent.rows - 1, right: extent.cols - 1 } });
    } catch (error) {
      console.warn("[wesheet] 조건부 서식을 그리지 못했어요.", error);
      return new Map();
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [wb, sheet, serial, extent.rows, extent.cols]);
  const frozenRows = Math.min(meta.freeze?.rows || 0, extent.rows - 1);
  const frozenCols = Math.min(meta.freeze?.cols || 0, extent.cols - 1);
  const frozenH = rowStarts[frozenRows];
  const frozenW = colStarts[frozenCols];
  const totalW = colStarts[extent.cols];
  const totalH = rowStarts[extent.rows];
  const bodyW = Math.max(0, size.width - HEADER_W - frozenW);
  const bodyH = Math.max(0, size.height - HEADER_H - frozenH);

  // 보이는 범위
  const firstRow = Math.max(frozenRows, indexAt(rowStarts, frozenH + scroll.y) - OVERSCAN);
  const lastRow = Math.min(extent.rows - 1, indexAt(rowStarts, frozenH + scroll.y + bodyH) + OVERSCAN);
  const firstCol = Math.max(frozenCols, indexAt(colStarts, frozenW + scroll.x) - OVERSCAN);
  const lastCol = Math.min(extent.cols - 1, indexAt(colStarts, frozenW + scroll.x + bodyW) + OVERSCAN);

  const onScroll = useCallback(() => {
    const el = bodyRef.current;
    setScroll({ x: el.scrollLeft, y: el.scrollTop });
    // 끝에 가까우면 더 그린다
    setExtent((current) => {
      const nearBottom = el.scrollTop + el.clientHeight > el.scrollHeight - 400;
      const nearRight = el.scrollLeft + el.clientWidth > el.scrollWidth - 400;
      if (!nearBottom && !nearRight) return current;
      return { rows: nearBottom ? Math.min(MAX_ROWS, current.rows + 500) : current.rows, cols: nearRight ? Math.min(MAX_COLS, current.cols + 20) : current.cols };
    });
  }, []);

  // ── 좌표 ──
  /** 화면 좌표 → { row, col, area: "cell"|"colhead"|"rowhead"|"corner" } */
  const hitTest = useCallback(
    (clientX, clientY) => {
      const rect = rootRef.current.getBoundingClientRect();
      const x = clientX - rect.left - HEADER_W;
      const y = clientY - rect.top - HEADER_H;
      const sheetX = x < frozenW ? x : x + scroll.x;
      const sheetY = y < frozenH ? y : y + scroll.y;
      const col = indexAt(colStarts, Math.max(0, sheetX));
      const row = indexAt(rowStarts, Math.max(0, sheetY));
      const area = x < 0 && y < 0 ? "corner" : y < 0 ? "colhead" : x < 0 ? "rowhead" : "cell";
      return { row, col, area, sheetX, sheetY };
    },
    [colStarts, rowStarts, frozenW, frozenH, scroll]
  );

  /** 활성 칸이 보이게 스크롤 */
  const reveal = useCallback(
    (row, col) => {
      const el = bodyRef.current;
      if (!el) return;
      if (row >= frozenRows) {
        const top = rowStarts[row] - frozenH;
        const bottom = rowStarts[row + 1] - frozenH;
        if (top < el.scrollTop) el.scrollTop = top;
        else if (bottom > el.scrollTop + el.clientHeight) el.scrollTop = bottom - el.clientHeight;
      }
      if (col >= frozenCols) {
        const left = colStarts[col] - frozenW;
        const right = colStarts[col + 1] - frozenW;
        if (left < el.scrollLeft) el.scrollLeft = left;
        else if (right > el.scrollLeft + el.clientWidth) el.scrollLeft = right - el.clientWidth;
      }
    },
    [rowStarts, colStarts, frozenRows, frozenCols, frozenH, frozenW]
  );

  const { active, range } = selection;
  useEffect(() => {
    if (active.row < extent.rows && active.col < extent.cols) reveal(active.row, active.col);
    else setExtent((current) => ({ rows: Math.max(current.rows, active.row + 50), cols: Math.max(current.cols, active.col + 5) }));
  }, [active.row, active.col, reveal, extent.rows, extent.cols]);

  // 개체를 새로 고르면(넣은 직후 등) 그 개체가 보이게 넘긴다: 오른쪽 아래 끝을 먼저, 왼쪽 위를 나중에
  const chosenId = objectRef.current;
  useEffect(() => {
    if (!chosenId) return;
    const item = objects.find((entry) => entry.id === chosenId);
    if (!item) return;
    const rect = anchorRect(sheet, item);
    const start = cellPointAt(sheet, rect.x, rect.y);
    const end = cellPointAt(sheet, rect.x + rect.width, rect.y + rect.height);
    reveal(Math.min(end.row, extent.rows - 1), Math.min(end.col, extent.cols - 1));
    reveal(Math.min(start.row, extent.rows - 1), Math.min(start.col, extent.cols - 1));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [chosenId]);

  // AI가 고친 곳으로 넘긴다
  const lastFlash = flashes[flashes.length - 1];
  useEffect(() => {
    if (lastFlash) reveal(Math.min(lastFlash.range.top, extent.rows - 1), Math.min(lastFlash.range.left, extent.cols - 1));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [lastFlash?.id]);

  // ── 선택 ──
  const select = useCallback(
    (row, col, extend = false) => {
      const r = Math.max(0, Math.min(MAX_ROWS - 1, row));
      const c = Math.max(0, Math.min(MAX_COLS - 1, col));
      if (extend) {
        const anchor = live.current.selection.active;
        onSelect({ active: anchor, range: { top: Math.min(anchor.row, r), left: Math.min(anchor.col, c), bottom: Math.max(anchor.row, r), right: Math.max(anchor.col, c) }, focus: { row: r, col: c } });
      } else {
        const merge = sheet.mergeAt(r, c);
        onSelect({ active: { row: merge ? merge.top : r, col: merge ? merge.left : c }, range: merge ? { ...merge } : { top: r, left: c, bottom: r, right: c }, focus: { row: r, col: c } });
      }
    },
    [onSelect, live, sheet]
  );

  const focusInput = useCallback(() => inputRef.current?.focus({ preventScroll: true }), []);
  useEffect(() => {
    if (!editing || editing.source === "cell") focusInput();
  }, [editing, focusInput, sheet]);

  // ── 마우스 ──
  const onMouseDown = (event) => {
    if (event.button !== 0 && event.button !== 2) return;
    // 편집 중인 글 상자 안을 누르면 글자 사이 커서만 옮긴다 (가리키기·칸 고르기를 하지 않는다)
    if (event.target.closest?.(".cell-editor")) return;
    // 그림·차트: 누르면 고르고, 끌면 옮기고, 손잡이를 끌면 크기를 바꾼다
    const objectEl = event.target.closest?.("[data-object]");
    if (objectEl) {
      const id = objectEl.dataset.object;
      const item = objects.find((entry) => entry.id === id);
      if (editing) onCommit(null);
      onObjectSelect?.(id);
      if (event.button === 0 && item) {
        dragRef.current = { kind: "object", id, handle: event.target.dataset?.handle || null, startX: event.clientX, startY: event.clientY, rect: pictureRect(item, colStarts, rowStarts, zoom), keep: item.kind === "picture", moved: false };
      }
      event.preventDefault();
      focusInput();
      return;
    }
    if (objectRef.current) onObjectSelect?.(null);
    const hit = hitTest(event.clientX, event.clientY);
    tabStart.current = null;
    if (event.button === 2) {
      // 오른쪽 단추: 선택 밖을 누르면 그 칸을 고른다. 키보드 초점은 칸 글 상자에 둔다 (메뉴를 닫은 뒤 바로 칠 수 있게)
      event.preventDefault();
      // 칸을 고치는 중(수식을 치는 중 포함)이면 칸을 고르지도 넣지도 않는다. 글 편집 메뉴만 뜬다
      if (editing) return;
      focusInput();
      if (hit.area === "cell" && !(hit.row >= range.top && hit.row <= range.bottom && hit.col >= range.left && hit.col <= range.right)) select(hit.row, hit.col);
      // 행·열 머리: 고른 행·열 밖을 누르면 그 행·열 전체를 고른다 (엑셀과 같다)
      const fullCols = range.top === 0 && range.bottom >= MAX_ROWS - 1;
      const fullRows = range.left === 0 && range.right >= MAX_COLS - 1;
      if (hit.area === "colhead" && !(fullCols && hit.col >= range.left && hit.col <= range.right)) {
        onSelect({ active: { row: 0, col: hit.col }, range: { top: 0, left: hit.col, bottom: MAX_ROWS - 1, right: hit.col }, focus: { row: 0, col: hit.col } });
      }
      if (hit.area === "rowhead" && !(fullRows && hit.row >= range.top && hit.row <= range.bottom)) {
        onSelect({ active: { row: hit.row, col: 0 }, range: { top: hit.row, left: 0, bottom: hit.row, right: MAX_COLS - 1 }, focus: { row: hit.row, col: 0 } });
      }
      return;
    }
    // 수식을 치는 중이면 누른 칸의 주소를 수식에 넣는다 (엑셀의 가리키기). 끌면 범위가 된다
    if (editing && hit.area === "cell") {
      const caret = caretOf(editing);
      if (canPoint(editing.text, caret, editing.point)) {
        event.preventDefault();
        const cell = { row: hit.row, col: hit.col };
        onPoint?.(insertPoint({ text: editing.text, caret, point: editing.point }, { anchor: cell, cell }));
        dragRef.current = { kind: "point", anchor: cell };
        return;
      }
    }
    if (editing) onCommit(null);
    // 열·행 머리 경계: 너비·높이 조절
    if (hit.area === "colhead") {
      const edge = Math.abs(colStarts[hit.col + 1] - hit.sheetX) < 4 ? hit.col : Math.abs(colStarts[hit.col] - hit.sheetX) < 4 && hit.col > 0 ? hit.col - 1 : -1;
      if (edge >= 0) {
        setResizing({ kind: "col", index: edge, start: event.clientX, size: colStarts[edge + 1] - colStarts[edge], delta: 0 });
        event.preventDefault();
        return;
      }
      const anchor = event.shiftKey ? selection.active : { row: 0, col: hit.col };
      onSelect({ active: { row: Math.max(0, frozenRows && !event.shiftKey ? 0 : anchor.row), col: anchor.col }, range: { top: 0, left: Math.min(anchor.col, hit.col), bottom: MAX_ROWS - 1, right: Math.max(anchor.col, hit.col) }, focus: { row: 0, col: hit.col } });
      dragRef.current = { kind: "col", anchor: anchor.col };
    } else if (hit.area === "rowhead") {
      const edge = Math.abs(rowStarts[hit.row + 1] - hit.sheetY) < 3 ? hit.row : -1;
      if (edge >= 0) {
        setResizing({ kind: "row", index: edge, start: event.clientY, size: rowStarts[edge + 1] - rowStarts[edge], delta: 0 });
        event.preventDefault();
        return;
      }
      const anchor = event.shiftKey ? selection.active : { row: hit.row, col: 0 };
      onSelect({ active: { row: anchor.row, col: 0 }, range: { top: Math.min(anchor.row, hit.row), left: 0, bottom: Math.max(anchor.row, hit.row), right: MAX_COLS - 1 }, focus: { row: hit.row, col: 0 } });
      dragRef.current = { kind: "row", anchor: anchor.row };
    } else if (hit.area === "corner") {
      onCommand("edit:selectAll");
    } else {
      select(hit.row, hit.col, event.shiftKey);
      dragRef.current = { kind: "cell" };
    }
    event.preventDefault();
    focusInput();
  };

  useEffect(() => {
    const onMove = (event) => {
      if (resizing) {
        setResizing((current) => ({ ...current, delta: (current.kind === "col" ? event.clientX : event.clientY) - current.start }));
        return;
      }
      const drag = dragRef.current;
      if (!drag || !(event.buttons & 1)) return;
      if (drag.kind === "object") {
        const dx = event.clientX - drag.startX;
        const dy = event.clientY - drag.startY;
        if (!drag.moved && Math.abs(dx) + Math.abs(dy) < 3) return;
        drag.moved = true;
        const r = drag.rect;
        let { left, top, width, height } = r;
        const h = drag.handle;
        if (!h) {
          left += dx;
          top += dy;
        } else {
          if (h.includes("e")) width = Math.max(8, r.width + dx);
          if (h.includes("s")) height = Math.max(8, r.height + dy);
          if (h.includes("w")) width = Math.max(8, r.width - dx);
          if (h.includes("n")) height = Math.max(8, r.height - dy);
          // 모서리: 그림은 비율을 지킨다 (Shift를 누르면 반대)
          if (h.length === 2 && drag.keep !== event.shiftKey) {
            const ratio = r.height / r.width;
            if (width / r.width > height / r.height) height = width * ratio;
            else width = height / ratio;
          }
          if (h.includes("w")) left = r.left + r.width - width;
          if (h.includes("n")) top = r.top + r.height - height;
        }
        drag.now = { left: Math.max(0, left), top: Math.max(0, top), width, height };
        setObjectDrag({ id: drag.id, rect: drag.now });
        return;
      }
      const hit = hitTest(event.clientX, event.clientY);
      if (drag.kind === "fill") {
        drag.target = fillTarget(drag.source, hit.row, hit.col);
        setFillPreview(drag.target);
        return;
      }
      if (drag.kind === "point") {
        const current = live.current.editing;
        if (!current?.point) return;
        const cell = { row: hit.row, col: hit.col };
        if (current.point.cell.row === cell.row && current.point.cell.col === cell.col) return;
        onPoint?.(insertPoint({ text: current.text, caret: current.point.end, point: current.point }, { anchor: drag.anchor, cell }));
        return;
      }
      if (drag.kind === "cell") select(hit.row, hit.col, true);
      else if (drag.kind === "col") onSelect({ ...selection, range: { top: 0, bottom: MAX_ROWS - 1, left: Math.min(drag.anchor, hit.col), right: Math.max(drag.anchor, hit.col) } });
      else if (drag.kind === "row") onSelect({ ...selection, range: { left: 0, right: MAX_COLS - 1, top: Math.min(drag.anchor, hit.row), bottom: Math.max(drag.anchor, hit.row) } });
    };
    const onUp = (event) => {
      const drag = dragRef.current;
      dragRef.current = null;
      if (drag?.kind === "object") {
        setObjectDrag(null);
        if (drag.moved && drag.now) {
          const scale = zoom / 100;
          const rect = drag.now;
          const from = pointFromPx(colStarts, rowStarts, rect.left, rect.top, zoom);
          const to = pointFromPx(colStarts, rowStarts, rect.left + rect.width, rect.top + rect.height, zoom);
          onObjectChange?.(drag.id, { x: rect.left / scale, y: rect.top / scale, width: rect.width / scale, height: rect.height / scale }, { from, to });
        }
        return;
      }
      // 칸·행·열 고르기를 마쳤다 (모양 복사가 여기서 입힌다)
      if (drag && (drag.kind === "cell" || drag.kind === "row" || drag.kind === "col")) onSelectEnd?.();
      if (drag?.kind === "fill") {
        setFillPreview(null);
        const { source, target } = drag;
        if (target && (target.top !== source.top || target.bottom !== source.bottom || target.left !== source.left || target.right !== source.right)) onFill?.(source, target, { alternate: event.ctrlKey || event.metaKey });
        return;
      }
      if (resizing) {
        const px = Math.max(4, resizing.size + resizing.delta) / (zoom / 100);
        const targets = [];
        const full = resizing.kind === "col" ? range.top === 0 && range.bottom >= MAX_ROWS - 1 : range.left === 0 && range.right >= MAX_COLS - 1;
        if (full && (resizing.kind === "col" ? resizing.index >= range.left && resizing.index <= range.right : resizing.index >= range.top && resizing.index <= range.bottom)) {
          targets.push(resizing.kind === "col" ? [range.left, range.right] : [range.top, range.bottom]);
        } else targets.push([resizing.index, resizing.index]);
        if (Math.abs(resizing.delta) > 1) (resizing.kind === "col" ? onResizeCol : onResizeRow)(targets[0][0], targets[0][1], px);
        setResizing(null);
      }
    };
    window.addEventListener("mousemove", onMove);
    window.addEventListener("mouseup", onUp);
    return () => {
      window.removeEventListener("mousemove", onMove);
      window.removeEventListener("mouseup", onUp);
    };
  }, [resizing, hitTest, select, onSelect, selection, range, zoom, onResizeCol, onResizeRow, onFill, onPoint, live, onSelectEnd, colStarts, rowStarts, onObjectChange]);

  /** 편집 중인 글 상자(칸 또는 수식 입력줄)의 커서 자리 */
  const caretOf = (current) => {
    const el = document.activeElement;
    if (el && (el.classList?.contains("cell-editor") || el.classList?.contains("formula-input")) && typeof el.selectionStart === "number") return el.selectionStart;
    return current.text.length;
  };

  /** 채우기 핸들을 끈 곳 → 채울 범위: 더 멀리 끈 쪽(세로·가로) 한 방향으로. 고른 범위 안으로 끌면 줄인다 */
  const fillTarget = (source, row, col) => {
    const down = row - source.bottom;
    const up = source.top - row;
    const right = col - source.right;
    const left = source.left - col;
    const vertical = Math.max(down, up);
    const horizontal = Math.max(right, left);
    if (vertical <= 0 && horizontal <= 0) {
      // 안으로: 끈 쪽 끝을 줄인다
      if (source.bottom - row >= source.right - col) return { ...source, bottom: Math.max(source.top, row) };
      return { ...source, right: Math.max(source.left, col) };
    }
    if (vertical >= horizontal) return down > 0 ? { ...source, bottom: row } : { ...source, top: Math.max(0, row) };
    return right > 0 ? { ...source, right: col } : { ...source, left: Math.max(0, col) };
  };

  /** 채우기 핸들 두 번 누르기: 옆 열의 데이터가 이어지는 데까지 아래로 (엑셀과 같다) */
  const fillDownToData = (source) => {
    const filled = (r, c) => {
      const value = sheet.value(r, c);
      return value !== null && value !== undefined && value !== "";
    };
    for (const c of [source.left - 1, source.right + 1]) {
      if (c < 0 || !filled(source.bottom + 1, c)) continue;
      let end = source.bottom + 1;
      while (end + 1 < MAX_ROWS && filled(end + 1, c)) end += 1;
      onFill?.(source, { ...source, bottom: end }, { alternate: false });
      return;
    }
  };

  // Ctrl+휠: 배율
  useEffect(() => {
    const el = rootRef.current;
    const onWheel = (event) => {
      if (!event.ctrlKey) return;
      event.preventDefault();
      onZoom(event.deltaY < 0 ? 1 : -1);
    };
    el.addEventListener("wheel", onWheel, { passive: false });
    return () => el.removeEventListener("wheel", onWheel);
  }, [onZoom]);

  // ── 키보드 (글 상자) ──
  const limits = { rows: extent.rows, cols: extent.cols };
  /** (row, col)이 숨은 행·열이면 sr·sc 쪽으로 보이는 데까지 간다. 끝까지 숨어 있으면 null */
  const visibleFrom = (row, col, sr, sc) => {
    const ok = (r, c) => r >= 0 && c >= 0 && r < MAX_ROWS && c < MAX_COLS;
    let r = row;
    let c = col;
    while (sr && ok(r, c) && sheet.rowHidden(r)) r += sr;
    while (sc && ok(r, c) && sheet.colHidden(c)) c += sc;
    // 움직이는 쪽만 본다: 숨은 행(이름 상자·찾기로 갈 수 있다)에 있어도 옆으로는 움직인다
    if (!ok(r, c) || (sr && sheet.rowHidden(r)) || (sc && sheet.colHidden(c))) return null;
    return { row: r, col: c };
  };

  const move = (dr, dc, extend) => {
    const { selection } = live.current;
    const { active } = selection;
    const from = extend ? selection.focus || active : active;
    tabStart.current = null;
    if (!extend && (dr || dc)) {
      // 병합 칸에서 나갈 때는 병합 범위 밖으로
      const merge = sheet.mergeAt(active.row, active.col);
      if (merge) {
        const row = dr > 0 ? merge.bottom + 1 : dr < 0 ? merge.top - 1 : active.row;
        const col = dc > 0 ? merge.right + 1 : dc < 0 ? merge.left - 1 : active.col;
        const target = visibleFrom(Math.max(0, row), Math.max(0, col), Math.sign(dr), Math.sign(dc));
        if (target) select(target.row, target.col);
        return;
      }
    }
    // 숨은 행·열에는 멈추지 않는다 (필터로 거른 행 포함)
    const target = visibleFrom(Math.max(0, Math.min(MAX_ROWS - 1, from.row + dr)), Math.max(0, Math.min(MAX_COLS - 1, from.col + dc)), Math.sign(dr), Math.sign(dc));
    if (target) select(target.row, target.col, extend);
  };

  /** Enter·Tab: 여러 칸을 골랐으면 그 안에서 돈다 (숨은 칸은 건너뛴다). 한 칸이면 Tab으로 옮겨 온 줄의 첫 열로 Enter가 돌아간다 */
  const step = (dr, dc) => {
    const { selection } = live.current;
    const { active, range } = selection;
    const multi = range.top !== range.bottom || range.left !== range.right;
    if (!multi) {
      if (dc) {
        const start = tabStart.current && tabStart.current.row === active.row ? tabStart.current : { row: active.row, col: active.col };
        move(dr, dc, false);
        tabStart.current = start;
        return;
      }
      const start = tabStart.current;
      if (dr > 0 && start && start.row === active.row) {
        tabStart.current = null;
        const target = visibleFrom(Math.min(MAX_ROWS - 1, active.row + 1), start.col, 1, 0);
        if (target) select(target.row, target.col);
        return;
      }
      return move(dr, dc, false);
    }
    let { row, col } = active;
    const cells = (range.bottom - range.top + 1) * (range.right - range.left + 1);
    for (let guard = 0; guard < Math.min(cells, 100000); guard += 1) {
      if (dc) {
        col += dc;
        if (col > range.right) [col, row] = [range.left, row + 1 > range.bottom ? range.top : row + 1];
        if (col < range.left) [col, row] = [range.right, row - 1 < range.top ? range.bottom : row - 1];
      } else {
        row += dr;
        if (row > range.bottom) [row, col] = [range.top, col + 1 > range.right ? range.left : col + 1];
        if (row < range.top) [row, col] = [range.bottom, col - 1 < range.left ? range.right : col - 1];
      }
      if (!sheet.rowHidden(row) && !sheet.colHidden(col)) break;
    }
    onSelect({ active: { row, col }, range, focus: selection.focus });
  };

  const onKeyDown = (event) => {
    const native = event.nativeEvent;
    if (native.isComposing || event.key === "Process") return;
    const { editing, selection } = live.current;
    const { active } = selection;
    const mod = event.ctrlKey || event.metaKey;
    // 함수 이름 목록이 떠 있으면: ↑↓로 고르고 Tab으로 넣는다. Esc는 목록만 닫는다. (Enter는 엑셀처럼 칸을 넣는다)
    if (editing && suggestions.length && !mod && !event.altKey) {
      if (event.key === "ArrowDown" || event.key === "ArrowUp") {
        event.preventDefault();
        setPicked((index) => (index + (event.key === "ArrowDown" ? 1 : suggestions.length - 1)) % suggestions.length);
        return;
      }
      if (event.key === "Tab" && !event.shiftKey) {
        event.preventDefault();
        acceptSuggestion(suggestions[Math.min(picked, suggestions.length - 1)]);
        return;
      }
      if (event.key === "Escape") {
        event.preventDefault();
        setDismissed(helpKey);
        return;
      }
    }
    if (editing) {
      if (event.key === "Enter" && mod && !event.altKey) {
        // Ctrl+Enter: 고른 칸 모두에 넣고 그 자리에 머문다
        event.preventDefault();
        onCommand("edit:fillSelection", editing.text);
      } else if (event.key === "Enter" && !event.altKey) {
        event.preventDefault();
        onCommit(editing.text);
        step(event.shiftKey ? -1 : 1, 0);
      } else if (event.key === "Enter" && event.altKey) {
        event.preventDefault();
        const el = event.target;
        const at = el.selectionStart;
        onEditText(`${editing.text.slice(0, at)}\n${editing.text.slice(el.selectionEnd)}`);
        requestAnimationFrame(() => el.setSelectionRange(at + 1, at + 1));
      } else if (event.key === "Tab") {
        event.preventDefault();
        onCommit(editing.text);
        step(0, event.shiftKey ? -1 : 1);
      } else if (event.key === "Escape") {
        event.preventDefault();
        onCancel();
      } else if (editing.mode === "enter" && ["ArrowUp", "ArrowDown", "ArrowLeft", "ArrowRight"].includes(event.key) && canPoint(editing.text, event.target.selectionStart ?? editing.text.length, editing.point)) {
        // 수식을 치는 중: 방향키로 가리킬 칸을 옮긴다 (Shift는 범위)
        event.preventDefault();
        const dr = event.key === "ArrowDown" ? 1 : event.key === "ArrowUp" ? -1 : 0;
        const dc = event.key === "ArrowRight" ? 1 : event.key === "ArrowLeft" ? -1 : 0;
        const base = editing.point?.cell || { row: editing.row, col: editing.col };
        const cell = { row: Math.max(0, Math.min(MAX_ROWS - 1, base.row + dr)), col: Math.max(0, Math.min(MAX_COLS - 1, base.col + dc)) };
        const anchor = event.shiftKey && editing.point ? editing.point.anchor : cell;
        onPoint?.(insertPoint({ text: editing.text, caret: event.target.selectionStart ?? editing.text.length, point: editing.point }, { anchor, cell }));
        reveal(cell.row, cell.col);
      } else if (editing.mode === "enter" && ["ArrowUp", "ArrowDown", "ArrowLeft", "ArrowRight"].includes(event.key)) {
        event.preventDefault();
        onCommit(editing.text);
        move(event.key === "ArrowDown" ? 1 : event.key === "ArrowUp" ? -1 : 0, event.key === "ArrowRight" ? 1 : event.key === "ArrowLeft" ? -1 : 0, false);
      } else if (event.key === "F2") {
        event.preventDefault();
        onStartEdit(editing.text, "edit");
      } else if (event.key === "F4") {
        // 커서 자리 참조의 $ 고정을 돌린다 (A1 → $A$1 → A$1 → $A1)
        event.preventDefault();
        const el = event.target;
        const next = cycleReference(editing.text, el.selectionStart ?? editing.text.length);
        if (next) {
          onEditText(next.text);
          requestAnimationFrame(() => el.setSelectionRange(next.caret, next.caret));
        }
      }
      return;
    }
    // 그림·차트를 고른 동안: Delete 지우기, Esc 풀기, Enter 차트 고치기. 다른 키(Ctrl 조합 빼고)는 고르기를 풀고 칸으로 간다
    if (objectRef.current) {
      if (event.key === "Delete" || event.key === "Backspace") {
        event.preventDefault();
        onObjectDelete?.(objectRef.current);
        return;
      }
      if (event.key === "Escape") {
        event.preventDefault();
        onObjectSelect?.(null);
        return;
      }
      if (event.key === "Enter" || event.key === "F2") {
        event.preventDefault();
        onObjectOpen?.(objectRef.current);
        return;
      }
      // 방향키: 조금씩 옮기기 (Ctrl은 1px, 그냥은 8px). Ctrl+[ ] 차례 바꾸기 (Shift는 맨 앞·맨 뒤)
      const nudge = { ArrowUp: [0, -1], ArrowDown: [0, 1], ArrowLeft: [-1, 0], ArrowRight: [1, 0] }[event.key];
      if (nudge) {
        event.preventDefault();
        const step = mod ? 1 : 8;
        onObjectNudge?.(objectRef.current, nudge[0] * step, nudge[1] * step);
        return;
      }
      if (mod && (event.code === "BracketRight" || event.code === "BracketLeft")) {
        event.preventDefault();
        const up = event.code === "BracketRight";
        onCommand(`object:${up ? (event.shiftKey ? "front" : "forward") : event.shiftKey ? "back" : "backward"}`);
        return;
      }
      if (!["Shift", "Control", "Alt", "Meta"].includes(event.key) && !mod) onObjectSelect?.(null);
    }
    if (event.key === "Escape") {
      // 복사한 범위 점선·모양 복사를 그만둔다
      onCommand("edit:escape");
      return;
    }
    // Alt+=: 자동 합계
    if (event.altKey && !mod && event.code === "Equal") {
      event.preventDefault();
      onCommand("formula:autosum");
      return;
    }
    // Shift+Space: 행 전체, Ctrl+Space: 열 전체
    if (event.key === " " && (event.shiftKey || mod) && !event.altKey) {
      event.preventDefault();
      onCommand(mod ? "select:cols" : "select:rows");
      return;
    }
    // Ctrl+PgUp·PgDn: 이전·다음 시트
    if (mod && (event.key === "PageDown" || event.key === "PageUp")) {
      event.preventDefault();
      onCommand(event.key === "PageDown" ? "sheet:next" : "sheet:prev");
      return;
    }
    // Alt+↓: 필터 머리글 칸이면 필터 메뉴 (엑셀과 같다)
    if (event.altKey && event.key === "ArrowDown") {
      const host = filters.find((item) => item.range.top === active.row && active.col >= item.range.left && active.col <= item.range.right);
      if (host) {
        event.preventDefault();
        const button = rootRef.current?.querySelector(`[data-filter="${CSS.escape(`${host.id}|${active.col}`)}"]`);
        const rect = (button || rootRef.current).getBoundingClientRect();
        onFilterMenu?.({ hostId: host.id, col: active.col, x: rect.left, y: rect.bottom + 2 });
        return;
      }
    }
    const arrows = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
    if (arrows[event.key]) {
      event.preventDefault();
      const [dr, dc] = arrows[event.key];
      if (mod) {
        const from = event.shiftKey ? selection.focus || active : active;
        const target = jump(sheet, from.row, from.col, dr, dc, limits);
        select(target.row, target.col, event.shiftKey);
      } else move(dr, dc, event.shiftKey);
      return;
    }
    const pageRows = Math.max(1, Math.floor(bodyH / ((rowStarts[1] - rowStarts[0]) || 20)) - 1);
    const keys = {
      Enter: () => step(event.shiftKey ? -1 : 1, 0),
      Tab: () => step(0, event.shiftKey ? -1 : 1),
      Home: () => (mod ? select(frozenRows, frozenCols, event.shiftKey) : select(active.row, 0, event.shiftKey)),
      End: () => {
        if (!mod) return;
        const used = sheet.usedRange();
        if (used) select(used.bottom, used.right, event.shiftKey);
      },
      PageDown: () => move(pageRows, 0, event.shiftKey),
      PageUp: () => move(-pageRows, 0, event.shiftKey),
      F2: () => onStartEdit(null, "edit"),
      Delete: () => onCommand("edit:clear"),
      Backspace: () => onStartEdit("", "enter"),
    };
    if (keys[event.key] && !(event.key === "Tab" && mod)) {
      event.preventDefault();
      keys[event.key]();
      return;
    }
    if (mod && !event.altKey) {
      const shortcuts = {
        z: "edit:undo",
        y: "edit:redo",
        a: "edit:selectAll",
        b: "format:bold",
        i: "format:italic",
        u: "format:underline",
        d: "edit:fillDown",
        r: "edit:fillRight",
        f: "edit:find",
        h: "edit:replace",
        s: "save",
        "5": "format:strike",
        ";": "insert:today",
      };
      const key = event.key.toLowerCase();
      // Ctrl+Shift+; 지금 시각, Ctrl+Shift+V 값만 붙여넣기 (paste 이벤트는 브라우저가 이어서 보낸다)
      if (event.code === "Semicolon" && event.shiftKey) {
        event.preventDefault();
        onCommand("insert:time");
        return;
      }
      if (key === "v" && event.shiftKey) {
        onCommand("paste:mode", "values");
        return;
      }
      // Ctrl+9 행 숨기기, Ctrl+Shift+9 행 숨기기 취소
      if (event.code === "Digit9") {
        event.preventDefault();
        onCommand(event.shiftKey ? "rows:unhide" : "rows:hide");
        return;
      }
      if (key === "l" && event.shiftKey) {
        event.preventDefault();
        onCommand("filter:toggle");
        return;
      }
      if (key === "z" && event.shiftKey) {
        event.preventDefault();
        onCommand("edit:redo");
        return;
      }
      if (shortcuts[key]) {
        event.preventDefault();
        onCommand(shortcuts[key]);
      }
    }
  };

  const onInput = (event) => {
    setCaret(event.target.selectionStart ?? event.target.value.length);
    setTypedName(true);
    if (!live.current.editing) onStartEdit(event.target.value, "enter");
    else onEditText(event.target.value);
  };

  // ── 수식 도움말 (함수 이름 목록·인수 설명). 칸 글 상자에서 칠 때만 ──
  const helpContext = editing && editing.source === "cell" ? formulaContext(editing.text, Math.min(caret, editing.text.length)) : null;
  const helpKey = helpContext ? `${helpContext.start}|${helpContext.prefix}` : null;
  // 커서 바로 뒤가 이름의 일부(글자·숫자·'('·'.')이면 이미 있는 이름 가운데라 띄우지 않는다
  const insideName = helpContext ? /^[A-Za-z0-9_.(]/.test(editing.text.slice(Math.min(caret, editing.text.length))) : false;
  const suggestions = helpContext && typedName && !insideName && helpKey !== dismissed ? suggestFunctions(helpContext.prefix) : [];
  const signature = helpContext && !suggestions.length && helpContext.fn && isKnownFunction(helpContext.fn) ? { fn: helpContext.fn, parts: signatureParts(helpContext.fn, helpContext.arg) } : null;
  useEffect(() => setPicked(0), [helpKey]);
  useLayoutEffect(() => {
    if (!suggestions.length && !signature) {
      if (helpBox) setHelpBox(null);
      return;
    }
    const rect = inputRef.current?.getBoundingClientRect();
    const root = rootRef.current?.getBoundingClientRect();
    if (!rect || !root) return;
    const next = { left: rect.left - root.left, top: rect.bottom - root.top + 2 };
    if (!helpBox || helpBox.left !== next.left || helpBox.top !== next.top) setHelpBox(next);
  });
  const acceptSuggestion = (name) => {
    const el = inputRef.current;
    const current = live.current.editing;
    if (!el || !current || !helpContext) return;
    const next = acceptFunction(current.text, Math.min(caret, current.text.length), helpContext.start, name);
    onEditText(next.text);
    setCaret(next.caret);
    requestAnimationFrame(() => el.setSelectionRange(next.caret, next.caret));
  };
  const trackCaret = (event) => {
    setCaret(event.target.selectionStart ?? 0);
    if (event.type === "keyup" && /^(Arrow|Home|End|Page)/.test(event.key)) setTypedName(false);
  };
  const onCompositionStart = () => {
    if (!live.current.editing) onStartEdit("", "enter");
  };

  // ── 복사·잘라내기·붙여넣기 (메뉴의 복사도 이 이벤트로 온다). 글 상자는 다시 만들어질 수 있어 표에서 받는다 ──
  useEffect(() => {
    const el = rootRef.current;
    const handle = (command) => (event) => {
      if (live.current.editing || !event.target.classList?.contains("cell-editor")) return;
      event.preventDefault();
      onCommand(command, event.clipboardData);
    };
    const listeners = [
      ["copy", handle("clipboard:copy")],
      ["cut", handle("clipboard:cut")],
      ["paste", handle("clipboard:paste")],
    ];
    for (const [name, listener] of listeners) el.addEventListener(name, listener);
    return () => {
      for (const [name, listener] of listeners) el.removeEventListener(name, listener);
    };
  }, [live, onCommand]);

  // ── 그리기 ──
  const looks = new Map();
  const lookOf = (s, kind) => {
    const keyName = `${s}|${kind}`;
    let found = looks.get(keyName);
    if (!found) {
      found = lookStyle(wb.styles.look(s), zoom, kind);
      looks.set(keyName, found);
    }
    return found;
  };

  const flashList = flashes.filter((item) => item.sheet === sheet);

  /** 한 칸(또는 병합 칸) */
  const renderCell = (row, col, ox, oy, merge, rowEnd) => {
    const cell = sheet.cells.get(cellKey(row, col));
    const cf = cfStyles.get(cellKey(row, col));
    const right = merge ? merge.right : col;
    const bottom = merge ? merge.bottom : row;
    const left = colStarts[col] - ox;
    const top = rowStarts[row] - oy;
    const width = colStarts[Math.min(right + 1, extent.cols)] - colStarts[col];
    const height = rowStarts[Math.min(bottom + 1, extent.rows)] - rowStarts[row];
    if (!cell && !merge && !cf) return null;
    const shown = conditionalText(cell ? displayOf(wb, sheet, row, col) : { text: "", kind: "empty", color: null }, cf, wb.date1904);
    const base = lookOf(cell?.s || 0, shown.kind === "string" ? "text" : shown.kind);
    const horizontal = base.horizontal;
    const style = withConditional(base.style, cf);
    // 왼쪽 맞춤 글은 오른쪽 빈 칸으로 넘쳐 보인다 (엑셀과 같다). 칸의 배경·테두리는 그대로 두고 글만 넘친다
    let spill = 0;
    if (!merge && shown.kind === "string" && horizontal === "left" && !style.whiteSpace && !cf?.icon) {
      let next = col + 1;
      const empty = (c) => {
        const other = sheet.cells.get(cellKey(row, c));
        return !other || (other.f === null && (other.v === null || other.v === ""));
      };
      while (next <= rowEnd && next < col + 12 && empty(next) && !sheet.mergeAt(row, next)) next += 1;
      spill = colStarts[next] - colStarts[col] - width;
    }
    if (!height || !width) return null;
    const color = cf?.font?.color || shown.color || style.color;
    return (
      <div
        key={`${row}:${col}`}
        className={`cell${merge ? " is-merged" : ""}${spill > 0 ? " is-spill" : ""}${shown.kind === "error" ? " is-error" : ""}${cf?.icon ? " has-icon" : ""}`}
        style={{ ...style, color, left, top, width, height, zIndex: merge || style.background ? 2 : 1, background: style.background || (merge ? "#fff" : undefined) }}
      >
        {cf?.bar && <CfBar bar={cf.bar} />}
        {cf?.icon && <CfIcon shape={cf.icon.shape} color={cf.icon.color} size={Math.max(10, Math.min(16, height - 4))} />}
        {shown.fillAt !== undefined && spill <= 0 ? (
          // 회계 형식(₩* #,##0): * 앞 글은 왼쪽 끝, 뒤 글은 오른쪽 끝 (엑셀처럼 칸을 채운다)
          <span className="cell-fill">
            <span>{shown.text.slice(0, shown.fillAt)}</span>
            <span>{shown.text.slice(shown.fillAt)}</span>
          </span>
        ) : (
          <span style={spill > 0 ? { maxWidth: width + spill - 6 } : undefined}>{shown.text}</span>
        )}
      </div>
    );
  };

  /** 한 구역(틀 고정 나눔의 한 칸) */
  const renderPane = (r0, r1, c0, c1, ox, oy, pane) => {
    const items = [];
    const area = { top: r0, left: c0, bottom: r1, right: c1 };
    if (meta.gridLines !== false) {
      for (let c = c0; c <= c1; c += 1) items.push(<div key={`v${c}`} className="gridline v" style={{ left: colStarts[c + 1] - ox - 1, top: rowStarts[r0] - oy, height: rowStarts[r1 + 1] - rowStarts[r0] }} />);
      for (let r = r0; r <= r1; r += 1) items.push(<div key={`h${r}`} className="gridline h" style={{ top: rowStarts[r + 1] - oy - 1, left: colStarts[c0] - ox, width: colStarts[c1 + 1] - colStarts[c0] }} />);
    }
    const merges = meta.merges.filter((m) => intersect(m, area));
    for (const merge of merges) items.push(renderCell(merge.top, merge.left, ox, oy, merge, c1));
    for (let r = r0; r <= r1; r += 1) {
      if (sheet.rowHidden(r)) continue;
      for (let c = c0; c <= c1; c += 1) {
        if (merges.length && merges.some((m) => r >= m.top && r <= m.bottom && c >= m.left && c <= m.right)) continue;
        const key = cellKey(r, c);
        if (sheet.cells.has(key) || cfStyles.has(key)) items.push(renderCell(r, c, ox, oy, null, c1));
      }
    }
    // 그림: 이 구역에 걸치는 것만
    const paneBox = { left: colStarts[c0], top: rowStarts[r0], right: colStarts[c1 + 1], bottom: rowStarts[r1 + 1] };
    // 그림·차트는 그림판 차례대로 (나중에 넣은 것이 위)
    for (const { kind, item, index } of drawn) {
      const box = pictureRect(item, colStarts, rowStarts, zoom);
      if (box.left > paneBox.right || box.top > paneBox.bottom || box.left + box.width < paneBox.left || box.top + box.height < paneBox.top) continue;
      const rect = { ...box, left: box.left - ox, top: box.top - oy };
      items.push(kind === "chart" ? <ChartBox key={`chart${index}`} chart={item.chart} name={item.name} rect={rect} /> : <PictureBox key={`pic${index}`} wb={wb} picture={item} rect={rect} />);
    }
    // 개체 누르는 자리, 고른 개체의 틀과 손잡이
    const inPane = (box) => !(box.left > paneBox.right || box.top > paneBox.bottom || box.left + box.width < paneBox.left || box.top + box.height < paneBox.top);
    objects.forEach((item) => {
      const box = pictureRect(item, colStarts, rowStarts, zoom);
      if (!inPane(box)) return;
      items.push(<div key={`hit${item.id}`} className="object-hit" data-object={item.id} title={item.name} style={{ left: box.left - ox, top: box.top - oy, width: box.width, height: box.height }} />);
    });
    const chosen = objectRef.current ? objects.find((item) => item.id === objectRef.current) : null;
    if (chosen) {
      const dragging = objectDrag && objectDrag.id === chosen.id;
      const box = dragging ? objectDrag.rect : pictureRect(chosen, colStarts, rowStarts, zoom);
      if (inPane(box)) {
        const style = { left: box.left - ox, top: box.top - oy, width: box.width, height: box.height };
        items.push(
          <div key="object-frame" className={`object-frame${dragging ? " is-ghost" : ""}`} style={style}>
            {!dragging &&
              [
                ["nw", 0, 0], ["n", 50, 0], ["ne", 100, 0], ["e", 100, 50], ["se", 100, 100], ["s", 50, 100], ["sw", 0, 100], ["w", 0, 50],
              ].map(([handle, x, y]) => <span key={handle} className="object-handle" data-object={chosen.id} data-handle={handle} style={{ left: `${x}%`, top: `${y}%` }} />)}
          </div>
        );
      }
    }
    // 자동 필터 단추 (머리글 칸 오른쪽 아래)
    for (const host of filters) {
      const r = host.range.top;
      if (r < r0 || r > r1 || sheet.rowHidden(r)) continue;
      const rowH = rowStarts[r + 1] - rowStarts[r];
      const size = Math.max(10, Math.min(Math.round(17 * (zoom / 100)), rowH - 2));
      for (let c = Math.max(c0, host.range.left); c <= Math.min(c1, host.range.right); c += 1) {
        const width = colStarts[c + 1] - colStarts[c];
        const criteria = host.columns.get(c);
        if (width < size + 2 || criteria?.hiddenButton) continue;
        const on = !!criteria && criteria.kind !== "none";
        items.push(
          <button
            key={`filter${host.id}|${c}`}
            type="button"
            tabIndex={-1}
            data-filter={`${host.id}|${c}`}
            className={`filter-button${on ? " is-on" : ""}`}
            title={on ? "필터가 걸려 있어요 (Alt+↓)" : "필터 (Alt+↓)"}
            aria-label={`${colToName(c)}열 필터`}
            style={{ left: colStarts[c + 1] - ox - size - 2, top: rowStarts[r + 1] - oy - size - 1, width: size, height: size }}
            onMouseDown={(event) => {
              event.stopPropagation();
              event.preventDefault();
            }}
            onDoubleClick={(event) => event.stopPropagation()}
            onClick={(event) => {
              event.stopPropagation();
              const box = event.currentTarget.getBoundingClientRect();
              onFilterMenu?.({ hostId: host.id, col: c, x: box.left, y: box.bottom + 2 });
            }}
          >
            <svg viewBox="0 0 16 16" aria-hidden="true">
              {on ? <path d="M2.5 3h11l-4.2 5v4.5l-2.6 1.3V8z" /> : <path d="M4 6l4 4 4-4z" />}
            </svg>
          </button>
        );
      }
    }
    // 선택
    const rect = (target, className, key) => {
      const shown = intersect(target, { top: r0, left: c0, bottom: r1, right: c1 });
      if (!shown) return null;
      const r2 = Math.min(target.bottom, extent.rows - 1);
      const c2 = Math.min(target.right, extent.cols - 1);
      return (
        <div
          key={key}
          className={className}
          style={{ left: colStarts[target.left] - ox, top: rowStarts[target.top] - oy, width: colStarts[c2 + 1] - colStarts[target.left], height: rowStarts[r2 + 1] - rowStarts[target.top] }}
        />
      );
    };
    const multi = range.top !== range.bottom || range.left !== range.right;
    if (multi) items.push(rect(range, "sel-range", "sel"));
    const activeMerge = sheet.mergeAt(active.row, active.col) || { top: active.row, left: active.col, bottom: active.row, right: active.col };
    items.push(rect(activeMerge, "sel-active", "active"));
    flashList.forEach((item) => items.push(rect(item.range, "ai-flash-cells", `flash${item.id}`)));
    // 수식에 넣은 참조 (점선)
    if (editing?.point) {
      const { anchor, cell } = editing.point;
      items.push(rect({ top: Math.min(anchor.row, cell.row), left: Math.min(anchor.col, cell.col), bottom: Math.max(anchor.row, cell.row), right: Math.max(anchor.col, cell.col) }, "point-ref", "point-ref"));
    }
    // 채우기 핸들 (고른 범위 오른쪽 아래의 작은 네모)과 끄는 동안의 점선
    if (fillPreview) items.push(rect(fillPreview, "fill-preview", "fill-preview"));
    // 복사한 범위 (Esc로 지운다)
    if (copied) items.push(rect(copied, "copy-marquee", "copy-marquee"));
    const handleArea = multi ? range : activeMerge;
    const hr = handleArea.bottom;
    const hc = handleArea.right;
    if (!editing && !fillPreview && hr < MAX_ROWS - 1 && hc < MAX_COLS - 1 && hr >= r0 && hr <= r1 && hc >= c0 && hc <= c1 && hr < extent.rows && hc < extent.cols) {
      items.push(
        <div
          key="fill-handle"
          className="fill-handle"
          title="끌어서 채우기 (두 번 누르면 옆 열 끝까지)"
          style={{ left: colStarts[hc + 1] - ox - 4, top: rowStarts[hr + 1] - oy - 4 }}
          onMouseDown={(event) => {
            if (event.button !== 0) return;
            event.stopPropagation();
            event.preventDefault();
            const source = { ...handleArea };
            dragRef.current = { kind: "fill", source, target: source };
            setFillPreview(source);
          }}
          onDoubleClick={(event) => {
            event.stopPropagation();
            fillDownToData({ ...handleArea });
          }}
        />
      );
    }
    if (resizing) {
      const at = resizing.kind === "col" ? colStarts[resizing.index] + Math.max(4, resizing.size + resizing.delta) - ox : rowStarts[resizing.index] + Math.max(4, resizing.size + resizing.delta) - oy;
      items.push(<div key="resize" className={`resize-line ${resizing.kind}`} style={resizing.kind === "col" ? { left: at } : { top: at }} />);
    }
    // 활성 칸의 글 상자
    // 활성 칸이 화면 밖으로 스크롤돼도 글 상자는 늘 있어야 키보드를 받는다
    const inFrozenRows = active.row < frozenRows;
    const inFrozenCols = active.col < frozenCols;
    const home = inFrozenRows && inFrozenCols ? "corner" : inFrozenRows ? "top" : inFrozenCols ? "left" : "body";
    if (home === pane) items.push(editorBox(ox, oy));
    return items;
  };

  const editorBox = (ox, oy) => {
    const merge = sheet.mergeAt(active.row, active.col);
    const right = Math.min(merge ? merge.right : active.col, extent.cols - 1);
    const bottom = Math.min(merge ? merge.bottom : active.row, extent.rows - 1);
    const left = colStarts[active.col] - ox;
    const top = rowStarts[active.row] - oy;
    const width = colStarts[right + 1] - colStarts[active.col];
    const height = rowStarts[bottom + 1] - rowStarts[active.row];
    const cell = sheet.cells.get(cellKey(active.row, active.col));
    const { style } = lookOf(cell?.s || 0, "string");
    const lines = editing ? editing.text.split("\n").length : 1;
    return (
      <textarea
        key="editor"
        ref={attachInput}
        className={`cell-editor${editing ? " is-editing" : ""}`}
        style={{
          left,
          top,
          minWidth: width,
          width: editing ? Math.max(width, Math.min(600, (editing.text.split("\n").reduce((a, line) => Math.max(a, line.length), 0) + 2) * 8 * (zoom / 100))) : width,
          height: editing ? Math.max(height, lines * 18 * (zoom / 100) + 6) : height,
          fontFamily: style.fontFamily,
          fontSize: style.fontSize,
          fontWeight: style.fontWeight,
          fontStyle: style.fontStyle,
        }}
        value={editing ? editing.text : ""}
        spellCheck={false}
        autoComplete="off"
        aria-label="칸 편집"
        onKeyDown={onKeyDown}
        onKeyUp={trackCaret}
        onSelect={trackCaret}
        onMouseUp={(event) => {
          setTypedName(false);
          trackCaret(event);
        }}
        onInput={onInput}
        onChange={() => {}}
        onCompositionStart={onCompositionStart}
        onFocus={() => {
          hadFocus.current = true;
        }}
        onBlur={(event) => {
          // 다른 요소로 초점이 옮겨 갔을 때만 놓는다 (글 상자가 없어지거나 창이 초점을 잃은 것은 그대로)
          if (event.relatedTarget) hadFocus.current = false;
          // 다른 곳(도구 막대 등)을 누르면 편집을 끝낸다. 수식 입력줄로 옮겨 갈 때는 그대로 둔다
          const current = live.current.editing;
          // 오른쪽 클릭 글 메뉴(잘라내기·복사·붙여넣기)로 옮겨 갈 때도 편집을 이어 간다
          if (current && current.source === "cell" && event.relatedTarget && !event.relatedTarget.closest?.(".formula-input, .context-menu")) onCommit(current.text);
        }}
      />
    );
  };

  // 머리
  const colHeads = (c0, c1, ox) => {
    const items = [];
    for (let c = c0; c <= c1; c += 1) {
      const width = colStarts[c + 1] - colStarts[c];
      if (!width) continue;
      const on = c >= range.left && c <= range.right;
      const full = on && range.top === 0 && range.bottom >= MAX_ROWS - 1;
      items.push(
        <div key={c} className={`head col${on ? " is-on" : ""}${full ? " is-full" : ""}${c > 0 && sheet.colHidden(c - 1) ? " has-hidden-before" : ""}`} style={{ left: colStarts[c] - ox, width }}>
          {colToName(c)}
        </div>
      );
    }
    return items;
  };
  const rowHeads = (r0, r1, oy) => {
    const items = [];
    for (let r = r0; r <= r1; r += 1) {
      const height = rowStarts[r + 1] - rowStarts[r];
      if (!height) continue;
      const on = r >= range.top && r <= range.bottom;
      const full = on && range.left === 0 && range.right >= MAX_COLS - 1;
      const filtered = filteredRanges.some((item) => r > item.top && r <= item.bottom);
      items.push(
        <div key={r} className={`head row${on ? " is-on" : ""}${full ? " is-full" : ""}${filtered ? " is-filtered" : ""}${r > 0 && !filtered && sheet.rowHidden(r - 1) ? " has-hidden-before" : ""}`} style={{ top: rowStarts[r] - oy, height }}>
          {r + 1}
        </div>
      );
    }
    return items;
  };

  const fontSize = `${12 * (zoom / 100)}px`;
  const hasFrozenRows = frozenRows > 0;
  const hasFrozenCols = frozenCols > 0;

  return (
    <div
      className={`grid${resizing ? ` is-resizing-${resizing.kind}` : ""}${painting ? " is-painting" : ""}${dropping ? " is-dropping" : ""}`}
      ref={rootRef}
      onMouseDown={onMouseDown}
      onDoubleClick={(event) => {
        const objectEl = event.target.closest?.("[data-object]");
        if (objectEl) {
          onObjectOpen?.(objectEl.dataset.object);
          return;
        }
        const hit = hitTest(event.clientX, event.clientY);
        if (hit.area === "cell") onStartEdit(null, "edit");
        else if (hit.area === "colhead") onCommand("cols:autofit");
      }}
      onContextMenu={(event) => {
        event.preventDefault();
        // 칸을 고치는 중이면 어디를 눌러도 고치는 글의 편집 메뉴 (칸 메뉴의 명령은 편집을 끝내 버린다)
        if (live.current.editing) {
          onContextMenu(event.clientX, event.clientY, "editing");
          return;
        }
        const objectEl = event.target.closest?.("[data-object]");
        onContextMenu(event.clientX, event.clientY, objectEl ? "object" : hitTest(event.clientX, event.clientY).area, objectEl?.dataset.object);
      }}
      onDragOver={(event) => {
        if (!onDropImages || !event.dataTransfer?.types?.includes("Files")) return;
        const items = [...(event.dataTransfer.items || [])];
        if (items.length && !items.some((item) => item.type.startsWith("image/"))) return;
        event.preventDefault();
        event.dataTransfer.dropEffect = "copy";
        if (!dropping) setDropping(true);
      }}
      onDragLeave={(event) => {
        if (!event.currentTarget.contains(event.relatedTarget)) setDropping(false);
      }}
      onDrop={(event) => {
        setDropping(false);
        const files = [...(event.dataTransfer?.files || [])].filter((file) => file.type.startsWith("image/"));
        if (!files.length || !onDropImages) return;
        event.preventDefault();
        const hit = hitTest(event.clientX, event.clientY);
        onDropImages(files, { row: hit.row, col: hit.col });
      }}
    >
      <div className="grid-corner" style={{ width: HEADER_W, height: HEADER_H }} />
      {/* 열 머리 */}
      <div className="grid-colheads" style={{ left: HEADER_W, height: HEADER_H, fontSize: Math.min(13, 12 * (zoom / 100)) }}>
        {hasFrozenCols && <div className="grid-layer">{colHeads(0, frozenCols - 1, 0)}</div>}
        <div className="grid-clip" style={{ left: frozenW }}>
          <div className="grid-layer" style={{ transform: `translateX(${-scroll.x}px)` }}>
            {colHeads(firstCol, lastCol, frozenW)}
          </div>
        </div>
      </div>
      {/* 행 머리 */}
      <div className="grid-rowheads" style={{ top: HEADER_H, width: HEADER_W, fontSize: Math.min(13, 12 * (zoom / 100)) }}>
        {hasFrozenRows && <div className="grid-layer">{rowHeads(0, frozenRows - 1, 0)}</div>}
        <div className="grid-clip" style={{ top: frozenH }}>
          <div className="grid-layer" style={{ transform: `translateY(${-scroll.y}px)` }}>
            {rowHeads(firstRow, lastRow, frozenH)}
          </div>
        </div>
      </div>
      {/* 고정 모서리·위·왼쪽 */}
      {hasFrozenRows && hasFrozenCols && (
        <div className="grid-pane" style={{ left: HEADER_W, top: HEADER_H, width: frozenW, height: frozenH, fontSize }}>
          {renderPane(0, frozenRows - 1, 0, frozenCols - 1, 0, 0, "corner")}
        </div>
      )}
      {hasFrozenRows && (
        <div className="grid-pane" style={{ left: HEADER_W + frozenW, top: HEADER_H, right: 0, height: frozenH, fontSize }}>
          <div className="grid-layer" style={{ transform: `translateX(${-scroll.x}px)` }}>
            {renderPane(0, frozenRows - 1, firstCol, lastCol, frozenW, 0, "top")}
          </div>
        </div>
      )}
      {hasFrozenCols && (
        <div className="grid-pane" style={{ left: HEADER_W, top: HEADER_H + frozenH, width: frozenW, bottom: 0, fontSize }}>
          <div className="grid-layer" style={{ transform: `translateY(${-scroll.y}px)` }}>
            {renderPane(firstRow, lastRow, 0, frozenCols - 1, 0, frozenH, "left")}
          </div>
        </div>
      )}
      {(hasFrozenRows || hasFrozenCols) && <div className="freeze-line" style={{ left: HEADER_W, top: HEADER_H, width: frozenW, height: frozenH }} />}
      {/* 수식 도움말: 함수 이름 목록 또는 인수 설명 */}
      {helpBox && suggestions.length > 0 && (
        <ul className="formula-suggest" role="listbox" aria-label="함수 이름" style={{ left: helpBox.left, top: helpBox.top }}>
          {suggestions.map((name, index) => (
            <li
              key={name}
              role="option"
              aria-selected={index === picked}
              className={index === picked ? "is-picked" : ""}
              onMouseDown={(event) => {
                event.preventDefault();
                event.stopPropagation();
                acceptSuggestion(name);
              }}
            >
              {name}
            </li>
          ))}
          <li className="formula-suggest-hint" aria-hidden="true">
            ↑↓ 고르기 · Tab 넣기 · Esc 닫기
          </li>
        </ul>
      )}
      {helpBox && !suggestions.length && signature && (
        <div className="formula-signature" role="tooltip" style={{ left: helpBox.left, top: helpBox.top }}>
          <b>{signature.fn}</b>(
          {signature.parts
            ? signature.parts.map((part, index) => (
                <span key={index}>
                  {index > 0 && ", "}
                  <span className={part.current ? "is-current" : ""}>{part.text}</span>
                </span>
              ))
            : "…"}
          )
        </div>
      )}
      {/* 나머지 (스크롤) */}
      <div className="grid-body" ref={bodyRef} onScroll={onScroll} style={{ left: HEADER_W + frozenW, top: HEADER_H + frozenH }}>
        <div className="grid-sizer" style={{ width: totalW - frozenW, height: totalH - frozenH, fontSize }}>
          {renderPane(firstRow, lastRow, firstCol, lastCol, frozenW, frozenH, "body")}
        </div>
      </div>
    </div>
  );
};

export default Grid;
