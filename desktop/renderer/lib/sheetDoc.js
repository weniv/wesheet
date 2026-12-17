// 탭 하나의 통합 문서: 엔진(desktop/xlsx)을 품고 되돌리기·다시 실행·AI 명령·저장을 맡는다.
// 사람의 편집과 AI 명령이 모두 edit()를 거쳐 되돌리기 한 단계가 된다. 화면은 subscribe로 바뀐 것을 듣는다.
import { openWorkbook, saveWorkbook, csvLosses } from "../../xlsx/io.js";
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
  let savedAt = null;
  let serial = 0;

  const notify = (info = {}) => {
    serial += 1;
    for (const listener of listeners) listener({ serial, ...info });
  };
  const top = () => undoStack[undoStack.length - 1] || null;

  const push = (tx) => {
    undoStack.push(tx);
    if (undoStack.length > MAX_UNDO) undoStack = undoStack.slice(-MAX_UNDO);
    redoStack = [];
  };

  const doc = {
    wb,
    get dirty() {
      return top() !== savedAt;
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
        redoStack.push(wb.revert(undoStack.pop()));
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
      undoStack.push(wb.revert(redoStack.pop()));
      recalculate(wb);
      notify({ label: "redo" });
      return 1;
    },

    markSaved() {
      savedAt = top();
      notify();
    },

    /** 저장할 바이트 (형식: xlsx·xlsm은 통합 문서, csv·tsv는 보이는 첫 시트의 값) */
    toBytes(format = "xlsx", { sheet = null } = {}) {
      return saveWorkbook(wb, format === "csv" || format === "tsv" ? "csv" : "xlsx", { sheet, delimiter: format === "tsv" ? "\t" :format === "csv" ? "," : null });
    },

    csvLosses: () => csvLosses(wb),
  };
  return doc;
};
