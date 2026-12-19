// 탭 하나의 통합 문서: 엔진(desktop/xlsx)을 품고 되돌리기·다시 실행·AI 명령·저장을 맡는다.
// 사람의 편집과 AI 명령이 모두 edit()를 거쳐 되돌리기 한 단계가 된다. 화면은 subscribe로 바뀐 것을 듣는다.
import { openWorkbook, saveWorkbook, csvLosses, hasMacros, macroLossNotice } from "../../xlsx/io.js";
import { createBlankWorkbook } from "../../xlsx/blank.js";
import { recalculate } from "../../xlsx/calc.js";
import { runCommand } from "../../xlsx/commands.js";

const MAX_UNDO = 100;

/**
 * @param {{ bytes?: Uint8Array, fileName?: string }} options bytes가 없으면 새 통합 문서
 */
export const createSheetDoc = ({ bytes = null, fileName = "" } = {}) => {
  const wb = bytes ? openWorkbook(bytes, fileName) : createBlankWorkbook();
  if (!bytes) recalculate(wb);
  const listeners = new Set();
  let undoStack = [];
  let redoStack = [];
  // 고친 상태의 번호: 편집마다 새 번호를 받고, 실행 취소·다시 실행은 그 편집의 번호를 그대로 따라다닌다
  // (취소했다 다시 하면 저장한 상태와 같다고 알아보기 위해)
  const ids = new WeakMap();
  let lastId = 0;
  let savedId = 0;
  let serial = 0;

  const notify = (info = {}) => {
    serial += 1;
    for (const listener of listeners) listener({ serial, ...info });
  };
  const top = () => undoStack[undoStack.length - 1] || null;
  const versionNow = () => (top() ? ids.get(top()) || 0 : 0);

  const push = (tx) => {
    lastId += 1;
    ids.set(tx, lastId);
    undoStack.push(tx);
    if (undoStack.length > MAX_UNDO) undoStack = undoStack.slice(-MAX_UNDO);
    redoStack = [];
  };

  const doc = {
    wb,
    get dirty() {
      return versionNow() !== savedId;
    },
    /** 지금 고친 상태의 번호 (저장하기 시작할 때 잡아 markSaved에 넘긴다) */
    get version() {
      return versionNow();
    },
    get canUndo() {
      return undoStack.length > 0;
    },
    get canRedo() {
      return redoStack.length > 0;
    },
    get serial() {
      return serial;
    },
    subscribe(listener) {
      listeners.add(listener);
      return () => listeners.delete(listener);
    },
    notify,

    /** 편집 하나 (실패하면 그동안 고친 것을 되돌리고 오류를 던진다) */
    edit(label, change) {
      wb.begin(label);
      let result;
      try {
        result = change(wb);
      } catch (error) {
        wb.revert(wb.commit());
        recalculate(wb);
        notify();
        throw error;
      }
      const tx = wb.commit();
      recalculate(wb);
      push(tx);
      notify({ label });
      return result;
    },

    /** AI 명령 (xlsx/commands.js). 고치는 명령은 되돌리기 한 단계 */
    runAi(name, args, context) {
      const result = runCommand(wb, name, args, context);
      if (result.edited) {
        push(result.tx);
        notify({ label: name, ai: true, changed: result.changed });
      }
      return result;
    },

    undo(steps = 1) {
      let count = 0;
      for (let i = 0; i < steps && undoStack.length; i += 1) {
        const done = undoStack.pop();
        const reverted = wb.revert(done);
        ids.set(reverted, ids.get(done) || 0);
        redoStack.push(reverted);
        count += 1;
      }
      if (count) {
        recalculate(wb);
        notify({ label: "undo" });
      }
      return count;
    },

    redo() {
      if (!redoStack.length) return 0;
      const undone = redoStack.pop();
      const reapplied = wb.revert(undone);
      ids.set(reapplied, ids.get(undone) || 0);
      undoStack.push(reapplied);
      recalculate(wb);
      notify({ label: "redo" });
      return 1;
    },

    /** @param {number} [version] 저장하려고 바이트를 만든 때의 doc.version. 그 뒤에 고친 것은 저장 안 된 채로 남는다 */
    markSaved(version = versionNow()) {
      savedId = version;
      notify();
    },

    /** 저장할 바이트 (형식: xlsx·xlsm은 통합 문서, csv·tsv는 보이는 첫 시트의 값) */
    toBytes(format = "xlsx", { sheet = null } = {}) {
      return saveWorkbook(wb, format === "csv" || format === "tsv" ? "csv" : format === "xlsm" ? "xlsm" : "xlsx", { sheet, delimiter: format === "tsv" ? "\t" : format === "csv" && wb.csv?.delimiter === "\t" && /\.tsv$/i.test(fileName) ? "," : null });
      // csv: 열 때 알아낸 구분자(세미콜론·탭)를 지킨다. 구분자 정보가 없는 새 문서·xlsx 내보내기는 쉼표(saveWorkbook의 기본값)
    },

    csvLosses: () => csvLosses(wb),
    /** 매크로(VBA)가 든 파일인가: xlsx로 저장하면 매크로가 사라진다 */
    hasMacros: () => hasMacros(wb),
    macroLossNotice: (format) => macroLossNotice(wb, format),
  };
  return doc;
};
