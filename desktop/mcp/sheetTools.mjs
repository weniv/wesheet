// MCP 도구의 실제 일. server.cjs가 처음 도구를 부를 때 이 파일을 읽는다.
//
// 고치는 도구는 되도록 켜져 있는 wesheet 앱에서 실행한다: 파일을 탭으로 열고(꺼져 있으면 앱을 켠다), 앱 화면이
// 같은 명령(xlsx/commands.js)을 실행해 고친 칸을 바로 보여 준다. 사용자는 Ctrl+Z로 되돌리거나 그대로 저장할 수 있다.
// 앱을 켤 수 없을 때만 파일에 바로 실행하고, 원본 옆 '이름 (AI 수정).xlsx'에 저장한다 (원본은 덮어쓰지 않는다).
import fs from "node:fs";
import path from "node:path";
import { XlsxError } from "../xlsx/workbook.js";
import { openWorkbook, saveWorkbook, isCsvPath, csvLosses, macroLossNotice } from "../xlsx/io.js";
import { createBlankWorkbook } from "../xlsx/blank.js";
import { OpError, runCommand } from "../xlsx/commands.js";
import { addSheet, formatRange, renameSheet, setFreeze, writeFormulas, writeValues } from "../xlsx/ops.js";
import { recalculate } from "../xlsx/calc.js";
import { parseA1 } from "../xlsx/formula/refs.js";
import { READ_LIMIT } from "../xlsx/read.js";
import { BridgeError, createBridge } from "./bridge.mjs";

export class ToolError extends Error {}
export { OpError, BridgeError, XlsxError };

const isMac = process.platform === "darwin";
const samePath = (a, b) => !!a && !!b && (isMac || process.platform === "linux" ? a === b : a.toLowerCase() === b.toLowerCase());
const isInside = (folder, file) => {
  const relative = path.relative(folder, file);
  return relative === "" || (!!relative && !relative.startsWith("..") && !path.isAbsolute(relative));
};
const SHEET_FILE = /\.(xlsx|xlsm|csv|tsv)$/i;
const IMAGE_FILE = /\.(png|jpe?g|gif|bmp)$/i;
const MAX_IMAGE_BYTES = 20 * 1024 * 1024;

/** 폴더 밖일 때 AI가 할 수 있는 일 (사용자에게 메뉴를 알려 주거나, 허락을 요청하는 도구를 쓴다) */
export const FOLDER_HELP =
  "등록하는 방법: ① request_folder_access 도구(path에 이 파일이나 폴더 경로)를 부르면 wesheet 창에 '이 폴더를 볼까요?' 확인 창이 떠요. 사용자가 [허락]을 누르면 바로 다룰 수 있어요. " +
  "② 또는 사용자가 wesheet 메뉴 AI → 'AI가 볼 폴더…'에서 폴더를 더하거나, 앱에서 이 파일을 직접 열면 돼요. settings.json을 직접 고치거나 앱을 끌 필요는 없어요.";

/** 결과가 넘칠 때 도구마다 알려 줄 좁히는 법 */
const NARROW_HINTS = {
  list_workbooks: "folder에 하위 폴더를 주어 좁혀 주세요.",
  find_cells: "path로 파일 하나를 고르거나 sheet·whole_cell·match_case로 좁혀 주세요.",
  read_range: "range를 좁히거나 max_cells를 줄여 주세요.",
  describe_sheet: "read_range로 필요한 범위만 읽어 주세요.",
  workbook_info: "describe_sheet·read_range로 필요한 시트만 보세요.",
};

/**
 * 도구 결과 글이 READ_LIMIT(24,000자)를 넘으면 줄 경계에서 자르고 좁히는 법을 덧붙인다.
 * Claude Code는 너무 긴 도구 결과를 통째로 버리므로 어떤 도구도 이보다 길게 돌려주지 않는다. 범위 읽기는 read.js에서 먼저 나눠 읽는다.
 */
export const capOutput = (text, name = "") => {
  const value = String(text ?? "");
  if (value.length <= READ_LIMIT) return value;
  const hint = NARROW_HINTS[name] || "범위를 좁혀 다시 불러 주세요.";
  const note = `\n\n(결과가 ${value.length.toLocaleString("en-US")}자로 길어 앞 ${READ_LIMIT.toLocaleString("en-US")}자 안쪽까지만 보였어요. ${hint})`;
  const room = READ_LIMIT - note.length;
  const lineEnd = value.lastIndexOf("\n", room);
  // 줄이 아주 길면(한 줄이 한도를 넘으면) 그 자리에서 자른다
  return `${value.slice(0, lineEnd > room / 2 ? lineEnd : room)}${note}`;
};

const readSettings = (userDataDir) => {
  try {
    return JSON.parse(fs.readFileSync(path.join(userDataDir, "settings.json"), "utf8"));
  } catch {
    return {};
  }
};

/** 원본 옆 작업 사본 이름. 이미 AI 사본이면 그 파일에 이어서 쓴다 */
export const workingCopyPath = (filePath) => {
  if (/ \(AI 수정(?: \d+)?\)\.[^.]+$/i.test(filePath)) return filePath;
  const { dir, name, ext } = path.parse(filePath);
  for (let n = 1; n < 1000; n += 1) {
    const candidate = path.join(dir, `${name} (AI 수정${n > 1 ? ` ${n}` : ""})${ext}`);
    if (!fs.existsSync(candidate)) return candidate;
  }
  throw new ToolError("저장할 새 파일 이름을 정하지 못했어요.");
};

/**
 * @param {{ userDataDir: string, launch?: () => void, live?: boolean }} options
 *   launch: 앱을 켜는 함수 (server.cjs). live=false면 앱을 쓰지 않는다 (시험용)
 */
export const createSheetTools = ({ userDataDir, launch, live = true }) => {
  const bridge = createBridge({ userDataDir, launch });
  const folders = () => (readSettings(userDataDir).aiFolders || []).filter((folder) => typeof folder === "string" && folder);

  /** 앱이 켜져 있으면 열린 파일 목록 (꺼져 있으면 null) */
  const openDocuments = async () => {
    if (!live) return null;
    const session = await bridge.current();
    if (!session) return null;
    try {
      return await bridge.call("list", {}, { start: false });
    } catch {
      return null;
    }
  };

  const allowed = (filePath, open) => folders().some((folder) => isInside(path.resolve(folder), filePath)) || (open || []).some((doc) => samePath(doc.path, filePath));

  /** 경로 풀기: 절대 경로 또는 첫 폴더 기준 상대 경로. "tab:번호"는 앱의 저장하지 않은 탭 */
  const resolveInput = async (input, { mustExist = true } = {}) => {
    if (typeof input !== "string" || !input.trim()) throw new ToolError("path에 시트 파일 경로를 주세요.");
    const raw = input.trim().replace(/^["']|["']$/g, "");
    const open = await openDocuments();
    if (/^tab:\d+$/i.test(raw)) {
      const tab = Number(raw.slice(4));
      const doc = (open || []).find((item) => item.tab === tab);
      if (!doc) throw new ToolError(`wesheet에 ${raw} 탭이 없어요. get_open_workbooks로 확인해 주세요.`);
      return { tab, path: doc.path || null, title: doc.title };
    }
    const base = folders()[0];
    const filePath = path.isAbsolute(raw) ? path.normalize(raw) : base ? path.resolve(base, raw) : null;
    if (!filePath) throw new ToolError("상대 경로를 쓰려면 AI가 볼 폴더가 있어야 해요. 절대 경로를 주세요.");
    if (/\.(xls|xlsb)$/i.test(filePath)) throw new ToolError("옛 엑셀 형식(.xls·.xlsb)은 열 수 없어요. 엑셀에서 .xlsx로 저장한 파일을 주세요.");
    if (!SHEET_FILE.test(filePath)) throw new ToolError("시트 파일(.xlsx·.xlsm·.csv·.tsv)만 다룰 수 있어요.");
    if (!allowed(filePath, open)) {
      throw new ToolError(`AI가 볼 수 있는 폴더 밖의 파일이에요: ${filePath}\n${FOLDER_HELP}`);
    }
    if (mustExist && !fs.existsSync(filePath)) throw new ToolError(`파일이 없어요: ${filePath}`);
    const tabDoc = (open || []).find((doc) => samePath(doc.path, filePath));
    return { tab: tabDoc?.tab ?? null, path: filePath, title: path.basename(filePath) };
  };

  /** nameFrom: 시트 이름·형식을 정할 파일 이름 (사본을 읽어도 원본 이름으로 열어 시트 이름이 사본 이름으로 바뀌지 않게) */
  const loadFile = (filePath, nameFrom = filePath) => {
    try {
      return openWorkbook(fs.readFileSync(filePath), path.basename(nameFrom));
    } catch (error) {
      if (error instanceof XlsxError) throw new ToolError(`${path.basename(filePath)}: ${error.message}`);
      throw error;
    }
  };

  /** 폴더 안 시트 파일 (깊이 4, 500개까지). 엑셀이 열어 둔 잠금 파일(~$…)은 뺀다 */
  const scan = (folder) => {
    const found = [];
    const visit = (dir, depth) => {
      if (depth > 4 || found.length >= 500) return;
      let entries = [];
      try {
        entries = fs.readdirSync(dir, { withFileTypes: true });
      } catch {
        return;
      }
      for (const entry of entries) {
        if (entry.name.startsWith(".") || entry.name === "node_modules") continue;
        const full = path.join(dir, entry.name);
        if (entry.isDirectory()) visit(full, depth + 1);
        else if (SHEET_FILE.test(entry.name) && !entry.name.startsWith("~")) found.push(full);
      }
    };
    visit(folder, 0);
    return found;
  };

  const describeOpen = (docs) =>
    docs.length
      ? docs
          .map(
            (doc) =>
              `- ${doc.active ? "[지금 보는 탭] " : ""}${doc.path || `tab:${doc.tab} (저장 안 한 새 파일 '${doc.title}')`}${doc.sheet ? ` — 지금 보는 시트 '${doc.sheet}'` : ""}${doc.dirty ? " (저장하지 않은 고친 내용 있음)" : ""}`
          )
          .join("\n")
      : "(열린 파일 없음)";

  // ── 읽기 ──

  const readCommand = async (name, args) => {
    const target = await resolveInput(args.path);
    if (target.tab !== null && live) {
      const result = await bridge.call("read", { tab: target.tab, command: name, args }, { start: false });
      return `${result.text}`;
    }
    const copy = existingCopy(target.path);
    const text = runCommand(loadFile(copy || target.path, target.path), name, args, { name: target.title }).text;
    return copy ? `${text}\n(앞서 고친 사본에서 읽었어요: ${copy})` : text;
  };

  // ── 고치기 ──

  /** 앱에서 고친다. 앱을 켤 수 없으면 null */
  const editLive = async (target, name, args) => {
    if (!live) return null;
    let tab = target.tab;
    const session = await bridge.ensure({ start: true });
    if (!session) return null;
    if (tab === null) {
      const opened = await bridge.call("open", { path: target.path });
      tab = opened.tab;
    }
    const result = await bridge.call("apply", { tab, command: name, args });
    return `${result.text}\n→ wesheet의 '${result.title}' 탭에서 바로 고쳤어요 (아직 저장 안 함). 사용자가 화면에서 확인하고 Ctrl+Z로 되돌리거나 저장할 수 있어요.`;
  };

  /**
   * 앱 없이 고친 원본 → 그 작업 사본. AI가 원본 경로로 이어서 고쳐도 같은 사본에 이어 쓴다
   * (예전에는 부를 때마다 원본에서 새로 시작해 '(AI 수정 2)…(AI 수정 12)'처럼 고친 것이 한 가지씩만 든 사본이 쌓였다).
   */
  const workingCopies = new Map();
  const copyKey = (filePath) => (isMac || process.platform === "linux" ? filePath : filePath.toLowerCase());
  const existingCopy = (filePath) => {
    const copy = workingCopies.get(copyKey(filePath));
    return copy && fs.existsSync(copy) ? copy : null;
  };

  const editFile = (target, name, args) => {
    const copy = existingCopy(target.path);
    const source = copy || target.path;
    const wb = loadFile(source, target.path);
    const result = runCommand(wb, name, args, { name: target.title });
    const output = copy || workingCopyPath(target.path);
    let warning = "";
    if (isCsvPath(output)) {
      // CSV는 첫 시트의 값만 담는다: 시트·그림·차트처럼 담을 수 없는 일은 성공이라 답하지 않고 막는다
      const losses = csvLosses(wb);
      const blocked = losses.filter((item) => /^시트 |그림·차트/.test(item));
      if (blocked.length) throw new ToolError(`CSV 파일에는 ${blocked.join(", ")}을(를) 저장할 수 없어서 아무것도 저장하지 않았어요. xlsx 파일에서 고치거나, create_workbook으로 xlsx를 새로 만들어 주세요.`);
      if (losses.length) warning = `\n(주의: CSV라서 ${losses.join(", ")}은(는) 저장되지 않았어요. 값만 남아요.)`;
    }
    fs.writeFileSync(output, saveWorkbook(wb, isCsvPath(output) ? "csv" : /\.xlsm$/i.test(output) ? "xlsm" : "xlsx"));
    if (!samePath(output, target.path)) workingCopies.set(copyKey(target.path), output);
    return `${result.text}${warning}\n→ wesheet를 켤 수 없어 파일에 바로 고쳤어요. 원본은 그대로 두고 ${copy ? "앞서 만든 사본에 이어서" : "새 파일에"} 저장했어요: ${output}\n(원본 경로로 이어서 고치거나 읽어도 이 사본을 써요.)`;
  };

  const editCommand = async (name, args) => {
    const target = await resolveInput(args.path);
    try {
      const done = await editLive(target, name, args);
      if (done !== null) return done;
    } catch (error) {
      // 앱이 명령을 거절한 것(범위 틀림 등)은 그대로 알린다
      if (!(error instanceof BridgeError) || !["UNREACHABLE", "CLOSED"].includes(error.code)) throw error;
    }
    if (target.tab !== null && !target.path) throw new ToolError("저장하지 않은 새 파일은 앱이 켜져 있어야 고칠 수 있어요.");
    return editFile(target, name, args);
  };

  /** 열린 파일 목록 (앱이 꺼져 있으면 빈 목록) */
  const tools = {
    list_workbooks: async ({ folder } = {}) => {
      const roots = folders();
      const open = (await openDocuments()) || [];
      const lines = [];
      if (folder) {
        const resolved = path.resolve(folder);
        if (!roots.some((root) => isInside(path.resolve(root), resolved))) throw new ToolError(`AI가 볼 수 있는 폴더 안이어야 해요: ${resolved}\n${FOLDER_HELP}`);
        roots.splice(0, roots.length, resolved);
      }
      if (!roots.length) lines.push("AI가 볼 폴더가 아직 없어요. request_folder_access로 사용자에게 폴더를 허락받거나, 사용자가 wesheet 메뉴 AI → 'AI가 볼 폴더…'에서 고를 수 있어요.");
      for (const root of roots) {
        const files = scan(root);
        lines.push(`폴더 ${root} (${files.length}개)`);
        for (const file of files) lines.push(`- ${path.relative(root, file)}`);
      }
      lines.push("", "wesheet에 열린 파일:", open.length ? describeOpen(open) : "(앱이 꺼져 있거나 열린 파일 없음)");
      return lines.join("\n");
    },

    get_open_workbooks: async () => {
      const open = await openDocuments();
      if (open === null) return "wesheet가 꺼져 있어요. open_workbook으로 파일을 열면 앱이 켜져요.";
      return describeOpen(open);
    },

    open_workbook: async ({ path: input, sheet } = {}) => {
      const target = await resolveInput(input);
      if (!live) throw new ToolError("앱을 쓸 수 없어요.");
      if (target.tab !== null) {
        await bridge.call("focus", { tab: target.tab, sheet });
        return `이미 열려 있는 '${target.title}' 탭을 앞으로 가져왔어요.`;
      }
      const opened = await bridge.call("open", { path: target.path, sheet });
      return `wesheet에서 '${opened.title}'을(를) 열었어요 (tab:${opened.tab}).`;
    },

    create_workbook: async ({ title = "", sheets = [], path: output, folder } = {}) => {
      const name = String(title || "새 시트").replace(/[\\/:*?"<>|]/g, " ").trim().slice(0, 80) || "새 시트";
      let filePath;
      if (output) {
        filePath = path.isAbsolute(output) ? path.normalize(output) : folders()[0] ? path.resolve(folders()[0], output) : null;
        if (!filePath) throw new ToolError("저장할 경로(path)를 절대 경로로 주세요.");
        if (!/\.xlsx$/i.test(filePath)) filePath += ".xlsx";
      } else {
        const base = folder ? path.resolve(folder) : folders()[0];
        if (!base) throw new ToolError("새 파일을 저장할 폴더가 없어요. path를 주거나, 사용자가 메뉴 AI → 'AI가 볼 폴더…'를 골라야 해요.");
        filePath = path.join(base, `${name}.xlsx`);
        for (let n = 2; fs.existsSync(filePath); n += 1) filePath = path.join(base, `${name} (${n}).xlsx`);
      }
      if (!folders().some((root) => isInside(path.resolve(root), filePath))) throw new ToolError(`AI가 볼 수 있는 폴더 안에만 새 파일을 만들 수 있어요: ${filePath}\n${FOLDER_HELP}`);
      if (fs.existsSync(filePath)) throw new ToolError(`이미 있는 파일이에요 (덮어쓰지 않아요): ${filePath}`);
      const list = Array.isArray(sheets) && sheets.length ? sheets : [{ name: "Sheet1" }];
      list.forEach((spec, index) => {
        if (!spec || typeof spec !== "object" || Array.isArray(spec)) throw new ToolError(`sheets[${index}]은 { name, values } 꼴의 객체여야 해요.`);
      });
      const wb = createBlankWorkbook({ sheetName: "Sheet1", title: title || name });
      wb.begin("create");
      list.forEach((spec, index) => {
        const sheet = index === 0 ? wb.worksheets[0] : addSheet(wb, spec.name || `Sheet${index + 1}`);
        if (index === 0 && spec.name && spec.name !== sheet.name) renameSheet(wb, sheet, spec.name);
        const values = Array.isArray(spec.values) ? spec.values.map((row) => (Array.isArray(row) ? row : [row])) : [];
        if (values.length) writeValues(wb, sheet, 0, 0, values);
        if (Array.isArray(spec.formulas) && spec.formulas.length) {
          writeFormulas(
            wb,
            sheet,
            spec.formulas.map((item) => {
              const cell = parseA1(String(item.cell || ""));
              if (!cell) throw new ToolError(`수식 칸 주소를 읽을 수 없어요: ${item.cell}`);
              return { row: cell.row, col: cell.col, formula: item.formula };
            })
          );
        }
        if (spec.header && values.length) {
          const width = Math.max(...values.map((row) => row.length));
          formatRange(wb, sheet, { top: 0, left: 0, bottom: 0, right: width - 1 }, { bold: true, fill: "#EEF2F7", border: "bottom" });
          setFreeze(wb, sheet, 1, 0);
        }
      });
      wb.commit();
      recalculate(wb);
      fs.mkdirSync(path.dirname(filePath), { recursive: true });
      fs.writeFileSync(filePath, saveWorkbook(wb, "xlsx"));
      let shown = "";
      if (live) {
        try {
          const opened = await bridge.call("open", { path: filePath, reveal: true });
          shown = `\nwesheet에서 열었어요 (tab:${opened.tab}).`;
        } catch {
          shown = "";
        }
      }
      return `새 파일을 만들었어요: ${filePath} (시트 ${list.length}개)${shown}`;
    },

    save_workbook: async ({ path: input, save_as: saveAs } = {}) => {
      const target = await resolveInput(input);
      if (target.tab === null && saveAs && target.path) {
        // 앱이 꺼져 있어도 save_as는 무시하지 않는다: 고친 사본(없으면 원본)을 새 이름으로 쓴다 (이미 있는 파일은 덮어쓰지 않는다)
        let out = path.isAbsolute(saveAs) ? path.normalize(saveAs) : path.resolve(path.dirname(target.path), saveAs);
        if (!/\.(xlsx|xlsm|csv|tsv)$/i.test(out)) out += ".xlsx";
        if (!folders().some((root) => isInside(path.resolve(root), out))) throw new ToolError(`AI가 볼 수 있는 폴더 안에만 저장할 수 있어요: ${out}\n${FOLDER_HELP}`);
        if (fs.existsSync(out)) throw new ToolError(`이미 있는 파일이에요 (덮어쓰지 않아요): ${out}`);
        const wb = loadFile(existingCopy(target.path) || target.path, target.path);
        const format = /\.csv$/i.test(out) ? "csv" : /\.tsv$/i.test(out) ? "tsv" : /\.xlsm$/i.test(out) ? "xlsm" : "xlsx";
        const notice = macroLossNotice(wb, format);
        if (notice) throw new ToolError(notice);
        let note = "";
        if (format === "csv" || format === "tsv") {
          const losses = csvLosses(wb);
          const blocked = losses.filter((item) => /^시트 |그림·차트/.test(item));
          if (blocked.length) throw new ToolError(`CSV 파일에는 ${blocked.join(", ")}을(를) 저장할 수 없어서 아무것도 저장하지 않았어요. xlsx로 저장해 주세요.`);
          if (losses.length) note = ` (CSV라 ${losses.join(", ")}은(는) 저장되지 않았어요)`;
        }
        fs.mkdirSync(path.dirname(out), { recursive: true });
        fs.writeFileSync(out, saveWorkbook(wb, format === "tsv" ? "csv" : format, { delimiter: format === "tsv" ? "\t" : format === "csv" && wb.csv?.delimiter === "\t" ? "," : null }), { flag: "wx" });
        return `저장했어요: ${out}${note}`;
      }
      if (target.tab === null) {
        const copy = target.path ? existingCopy(target.path) : null;
        return copy ? `앱에 열려 있지 않은 파일이에요. 고친 내용은 이미 이 파일에 저장되어 있어요: ${copy}` : "앱에 열려 있지 않은 파일이에요. 고친 내용은 이미 'AI 수정' 파일에 있어요.";
      }
      let as = null;
      if (saveAs) {
        as = path.isAbsolute(saveAs) ? path.normalize(saveAs) : path.resolve(target.path ? path.dirname(target.path) : folders()[0] || ".", saveAs);
        if (!/\.(xlsx|xlsm|csv|tsv)$/i.test(as)) as += ".xlsx";
        if (!folders().some((root) => isInside(path.resolve(root), as)) && !samePath(as, target.path)) throw new ToolError(`AI가 볼 수 있는 폴더 안에만 저장할 수 있어요: ${as}\n${FOLDER_HELP}`);
        if (fs.existsSync(as) && !samePath(as, target.path)) throw new ToolError(`이미 있는 파일이에요 (덮어쓰지 않아요): ${as}`);
      } else if (!target.path) throw new ToolError("저장한 적 없는 새 파일이에요. save_as에 경로를 주세요.");
      const result = await bridge.call("save", { tab: target.tab, path: as }, { start: false });
      return `저장했어요: ${result.path}${result.note ? ` (${result.note})` : ""}`;
    },

    request_folder_access: async ({ path: input, reason = "" } = {}) => {
      if (typeof input !== "string" || !input.trim()) throw new ToolError("path에 볼 폴더나 파일의 절대 경로를 주세요.");
      const raw = input.trim().replace(/^["']|["']$/g, "");
      if (!path.isAbsolute(raw)) throw new ToolError("path는 절대 경로로 주세요.");
      const target = path.resolve(raw);
      if (folders().some((root) => isInside(path.resolve(root), target))) return `이미 볼 수 있어요: ${target}`;
      if (!live) throw new ToolError("앱을 쓸 수 없어요.");
      // 사용자 허락은 앱 창에서만 받는다. 앱을 몰래 켜서 묻지 않는다
      const session = await bridge.current();
      if (!session) {
        throw new ToolError(
          "wesheet가 꺼져 있어 허락을 물을 수 없어요. 사용자에게 wesheet를 켜 달라고 한 뒤 다시 부르거나, 메뉴 AI → 'AI가 볼 폴더…'에서 폴더를 더해 달라고 안내해 주세요."
        );
      }
      // 사용자가 답할 때까지 기다린다 (5분)
      const result = await bridge.call("requestFolder", { path: target, reason: String(reason || "") }, { start: false, timeout: 5 * 60_000 });
      if (result.status === "already") return `이미 볼 수 있어요: ${result.folder}`;
      if (result.status === "granted") return `사용자가 허락했어요. 이제 이 폴더 안의 시트 파일을 다룰 수 있어요: ${result.folder}`;
      return `사용자가 거절했어요: ${result.folder}\n이 폴더의 파일은 다룰 수 없어요. 다시 묻지 말고, 필요하면 사용자에게 까닭을 설명해 주세요.`;
    },

    undo_last_edit: async ({ path: input, steps = 1 } = {}) => {
      const target = await resolveInput(input);
      if (target.tab === null) throw new ToolError("앱에 열린 파일만 되돌릴 수 있어요.");
      const result = await bridge.call("undo", { tab: target.tab, steps: Math.max(1, Math.min(50, Number(steps) || 1)) }, { start: false });
      return `${result.count}번 되돌렸어요.`;
    },

    find_cells: async (args = {}) => {
      if (args.path) return readCommand("find_cells", args);
      // 폴더 전체에서
      if (!args.query) throw new ToolError("query에 찾을 글을 주세요.");
      const open = (await openDocuments()) || [];
      const files = folders().flatMap((root) => scan(path.resolve(root)));
      const lines = [];
      for (const file of files.slice(0, 200)) {
        try {
          const tabDoc = open.find((doc) => samePath(doc.path, file));
          const text = tabDoc
            ? (await bridge.call("read", { tab: tabDoc.tab, command: "find_cells", args: { ...args, limit: 10 } }, { start: false })).text
            : runCommand(loadFile(file), "find_cells", { ...args, limit: 10 }).text;
          if (!/찾지 못했어요/.test(text)) lines.push(`■ ${file}\n${text}`);
        } catch {
          // 열 수 없는 파일은 건너뛴다
        }
        if (lines.length >= 30) break;
      }
      return lines.length ? lines.join("\n") : `'${args.query}'을(를) 어느 파일에서도 찾지 못했어요.`;
    },
  };

  /** 그림 넣기: 파일은 이 서버가 읽어(AI가 볼 폴더 안만) 바이트로 넘긴다 */
  tools.insert_image = async (args = {}) => {
    const { image_path: imagePath, ...rest } = args;
    if (imagePath) {
      const raw = String(imagePath).trim().replace(/^["']|["']$/g, "");
      const base = folders()[0];
      const file = path.isAbsolute(raw) ? path.normalize(raw) : base ? path.resolve(base, raw) : null;
      if (!file) throw new ToolError("상대 경로를 쓰려면 AI가 볼 폴더가 있어야 해요. image_path에 절대 경로를 주세요.");
      if (!IMAGE_FILE.test(file)) throw new ToolError("PNG·JPG·GIF·BMP 그림 파일만 넣을 수 있어요. 다른 형식은 PNG로 바꿔 주세요.");
      if (!folders().some((folder) => isInside(path.resolve(folder), file))) throw new ToolError(`AI가 볼 수 있는 폴더 밖의 그림이에요: ${file}\n${FOLDER_HELP}`);
      let size;
      try {
        size = fs.statSync(file).size;
      } catch {
        throw new ToolError(`그림 파일이 없어요: ${file}`);
      }
      if (size > MAX_IMAGE_BYTES) throw new ToolError(`그림이 너무 커요 (${Math.round(size / 1024 / 1024)}MB). 20MB 아래로 줄여 주세요.`);
      rest.image_base64 = fs.readFileSync(file).toString("base64");
      rest.image_name = rest.image_name || path.basename(file);
      if (!rest.name) rest.name = path.parse(file).name.slice(0, 100);
    }
    if (!rest.image_base64) throw new ToolError("image_path(그림 파일) 또는 image_base64를 주세요.");
    return editCommand("insert_image", rest);
  };

  for (const name of ["workbook_info", "describe_sheet", "read_range"]) tools[name] = (args = {}) => readCommand(name, args);
  for (const name of [
    "write_values", "write_formulas", "clear_range", "insert_rows", "delete_rows", "insert_columns", "delete_columns", "sort_range", "format_range",
    "merge_cells", "set_column_width", "set_row_height", "freeze_panes", "filter_rows", "add_sheet", "rename_sheet", "delete_sheet",
    "insert_chart", "edit_object",
  ]) {
    tools[name] = (args = {}) => editCommand(name, args);
  }
  // 어떤 도구도 READ_LIMIT보다 긴 글을 돌려주지 않는다 (앱에서 읽은 결과도 같다)
  for (const [name, run] of Object.entries(tools)) tools[name] = async (args = {}) => capOutput(await run(args), name);
  return { tools, resolveInput, bridge };
};
