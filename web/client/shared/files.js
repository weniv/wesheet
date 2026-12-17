// 브라우저에서 파일 고르기·읽기·내려받기. 탭 틀(host)과 시트 화면(doc)이 함께 쓴다 (wenote 가족 웹판과 같은 짜임).
//
// Chrome·Edge는 파일 접근 API(showOpenFilePicker)로 고른 파일을 그 자리에 다시 저장할 수 있다.
// 그 밖의 브라우저는 <input type=file>로 열고, 저장하면 내려받기 폴더에 내려받는다.
// 고르기 창은 탭 틀(맨 위 창)에서 띄운다. 사용자가 누른 것(활성화)은 시트 화면(iframe)에서 맨 위 창으로 올라가지만 거꾸로는 가지 않아서다.

import { notZipReason } from "../../../desktop/xlsx/parts.js";
import { assertFileUnchanged, fileRevision } from "./fileSafety.js";

export const MAX_SHEET_BYTES = 200 * 1024 * 1024;

const TYPES = {
  xlsx: { mime: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", label: "xlsx 통합 문서" },
  xlsm: { mime: "application/vnd.ms-excel.sheet.macroEnabled.12", label: "매크로 포함 통합 문서 (xlsm)" },
  csv: { mime: "text/csv", label: "CSV (쉼표로 나눈 값)" },
  tsv: { mime: "text/tab-separated-values", label: "TSV (탭으로 나눈 값)" },
};

export const extOf = (name) => (/\.([^.]+)$/.exec(name || "")?.[1] || "").toLowerCase();
export const isSheetName = (name) => Object.hasOwn(TYPES, extOf(name));
export const isOldSheetName = (name) => ["xls", "xlsb"].includes(extOf(name));
export const isSheetFile = (file) => isSheetName(file.name) || isOldSheetName(file.name);

export const readBytes = async (file) => new Uint8Array(await file.arrayBuffer());

/** 시트 파일 바이트를 읽는다 (desktop/main/files.cjs readSheetFile과 같다) */
export const readSheet = async (file) => {
  if (isOldSheetName(file.name)) {
    // 이름만 .xls이고 속은 xlsx(zip)·한셀·HTML인 파일이 실제로 있다
    const head = new Uint8Array(await file.slice(0, 512).arrayBuffer());
    if (head[0] === 0x50 && head[1] === 0x4b) throw new Error("이름은 .xls이지만 속은 xlsx 파일이에요. 확장자를 .xlsx로 바꾸면 열 수 있어요.");
    throw new Error(notZipReason(head) || `${extOf(file.name) === "xlsb" ? "바이너리 통합 문서(.xlsb)" : "옛 엑셀 형식(.xls)"}는 열 수 없어요. 엑셀에서 .xlsx로 저장한 뒤 열어 주세요.`);
  }
  if (!isSheetName(file.name)) throw new Error("xlsx·xlsm·csv·tsv 파일만 열 수 있어요.");
  if (file.size > MAX_SHEET_BYTES) throw new Error("200MB가 넘는 파일은 열 수 없어요.");
  const bytes = await readBytes(file);
  if (extOf(file.name) === "xlsx" || extOf(file.name) === "xlsm") {
    // zip은 PK로 시작한다. 암호 걸린 xlsx와 옛 xls(복합 문서)는 D0 CF 11 E0
    if (bytes[0] === 0xd0 && bytes[1] === 0xcf) throw new Error("암호가 걸린 파일이거나 이름만 xlsx인 옛 형식(.xls)이에요. 엑셀에서 암호를 풀거나 .xlsx로 다시 저장해 주세요.");
    if (bytes[0] !== 0x50 || bytes[1] !== 0x4b) throw new Error(notZipReason(bytes) || "xlsx 파일이 아니에요.");
  }
  return bytes;
};

/** 맨 위 창 (탭 틀). 시트 화면을 따로 열었으면 그 창 */
export const topWindow = () => {
  try {
    return window.top.wsheetHost ? window.top : window;
  } catch {
    return window;
  }
};

export const canPickHandles = () => typeof topWindow().showOpenFilePicker === "function";
export const canSaveHandles = () => typeof topWindow().showSaveFilePicker === "function";

const OPEN_TYPES = [
  {
    description: "시트 파일",
    accept: { [TYPES.xlsx.mime]: [".xlsx"], [TYPES.xlsm.mime]: [".xlsm"], "text/csv": [".csv"], "text/tab-separated-values": [".tsv"] },
  },
];
const ACCEPT = ".xlsx,.xlsm,.csv,.tsv,.xls,.xlsb";

const isAbort = (error) => error?.name === "AbortError";

/**
 * 시트 파일을 고른다.
 * @returns {Promise<null | Array<{ file: File, handle: FileSystemFileHandle | null }>>} 취소하면 null
 */
export const pickFiles = async ({ multiple = true, id = "wenote-sheet-open" } = {}) => {
  const win = topWindow();
  if (typeof win.showOpenFilePicker === "function") {
    try {
      const handles = await win.showOpenFilePicker({ id, multiple, types: OPEN_TYPES, excludeAcceptAllOption: false });
      return Promise.all(handles.map(async (handle) => ({ file: await handle.getFile(), handle })));
    } catch (error) {
      if (isAbort(error)) return null;
      // 막혀 있으면(정책·iframe 등) 평범한 고르기 창으로
      console.warn("[wesheet] 파일 접근 API를 쓰지 못해 기본 고르기 창을 띄워요.", error);
    }
  }
  return pickWithInput(win.document, { accept: ACCEPT, multiple });
};

const pickWithInput = (doc, { accept, multiple }) =>
  new Promise((resolve) => {
    const input = doc.createElement("input");
    input.type = "file";
    input.accept = accept;
    input.multiple = multiple;
    input.style.display = "none";
    let done = false;
    const finish = (value) => {
      if (done) return;
      done = true;
      input.remove();
      resolve(value);
    };
    input.addEventListener("change", () => finish(input.files?.length ? [...input.files].map((file) => ({ file, handle: null })) : null));
    input.addEventListener("cancel", () => finish(null));
    doc.body.appendChild(input);
    input.click();
  });

/** 저장할 파일을 고른다 (파일 접근 API가 있을 때만). 지금 형식을 맨 앞에. 취소하면 null */
export const pickSaveHandle = async (suggestedName, format = "xlsx") => {
  const win = topWindow();
  const order = format === "xlsm" ? ["xlsm"] : [format, ...["xlsx", "csv", "tsv"].filter((item) => item !== format)];
  const types = order.filter((item) => TYPES[item]).map((item) => ({ description: TYPES[item].label, accept: { [TYPES[item].mime]: [`.${item}`] } }));
  try {
    return await win.showSaveFilePicker({ id: "wenote-sheet-save", suggestedName, types });
  } catch (error) {
    if (isAbort(error)) return null;
    throw error;
  }
};

/** 그 파일에 쓸 수 있게 허락을 받는다 (처음 한 번 묻는다). 사용자가 누른 직후에 불러야 한다 */
export const ensureWritable = async (handle) => {
  const options = { mode: "readwrite" };
  if ((await handle.queryPermission?.(options)) === "granted") return true;
  return (await handle.requestPermission?.(options)) === "granted";
};

export const writeHandle = async (handle, bytes, expected = null) => {
  await assertFileUnchanged(handle, expected);
  const writable = await handle.createWritable();
  try {
    await writable.write(bytes);
    await writable.close();
    return fileRevision(await handle.getFile());
  } catch (error) {
    await writable.abort?.().catch(() => {});
    throw error;
  }
};

/** 파일 접근 API가 없으면 내려받기로 저장한다 */
export const download = (bytes, name) => {
  const win = topWindow();
  // 시트 화면(iframe)을 닫아도 내려받기가 끊기지 않게 맨 위 창의 주소로 만든다
  const url = win.URL.createObjectURL(new win.Blob([bytes], { type: TYPES[extOf(name)]?.mime || "application/octet-stream" }));
  const link = win.document.createElement("a");
  link.href = url;
  link.download = name;
  link.style.display = "none";
  win.document.body.appendChild(link);
  link.click();
  link.remove();
  win.setTimeout(() => win.URL.revokeObjectURL(url), 60 * 1000);
};

export const describeWriteError = (error) => {
  if (error?.name === "NotAllowedError") return "이 파일에 쓸 수 있게 허락하지 않았어요. 다른 이름으로 저장해 주세요.";
  if (error?.name === "NoModificationAllowedError" || error?.name === "InvalidStateError") {
    return "다른 프로그램(엑셀 등)이 이 파일을 쓰고 있거나 쓸 수 없는 곳이에요. 그 프로그램에서 닫거나 다른 이름으로 저장해 주세요.";
  }
  if (error?.name === "QuotaExceededError") return "디스크에 남은 자리가 없어요.";
  return error?.message || String(error);
};
