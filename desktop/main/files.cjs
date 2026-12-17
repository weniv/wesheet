// 시트 파일(xlsx·xlsm·csv·tsv) 읽고 쓰기 (메인 프로세스).
// 파일을 풀고 고치고 묶는 일은 시트 화면이 하고(desktop/xlsx), 여기서는 형식을 가려 바이트만 읽고 쓴다.
const fs = require("node:fs");
const path = require("node:path");

/** 다루는 형식: 확장자 → { ext, label } */
const SHEET_TYPES = {
  xlsx: { ext: "xlsx", label: "xlsx 통합 문서" },
  xlsm: { ext: "xlsm", label: "매크로 포함 통합 문서 (xlsm)" },
  csv: { ext: "csv", label: "CSV (쉼표로 나눈 값)" },
  tsv: { ext: "tsv", label: "TSV (탭으로 나눈 값)" },
};
const SHEET_EXTENSIONS = Object.keys(SHEET_TYPES);

const extOf = (filePath) => path.extname(filePath || "").slice(1).toLowerCase();
/** 형식 id (모르는 파일이면 null) */
const formatOfPath = (filePath) => (SHEET_TYPES[extOf(filePath)] ? extOf(filePath) : null);
const isSheetPath = (filePath) => !!formatOfPath(filePath);
/** 열 수 없는 형식 */
const OLD_FORMATS = {
  xls: "옛 엑셀 형식(.xls)은 열 수 없어요. 엑셀에서 '다른 이름으로 저장 → Excel 통합 문서(.xlsx)'로 바꾼 뒤 열어 주세요.",
  xlsb: "바이너리 통합 문서(.xlsb)는 열 수 없어요. 엑셀에서 .xlsx로 저장한 뒤 열어 주세요.",
};
const isOldSheetPath = (filePath) => Object.hasOwn(OLD_FORMATS, extOf(filePath));

const fileError = (message, code) => Object.assign(new Error(message), { code });

/** 시트 파일 바이트를 읽는다. xlsx인데 zip이 아니면(암호 걸린 파일·옛 형식) 알려 준다 */
/** zip이 아닌 파일의 정체 (desktop/xlsx/parts.js notZipReason과 같다) */
const notZipReason = (bytes) => {
  const head = bytes.subarray(0, 512).toString("latin1");
  if (head.startsWith("H\0C\0e\0l\0l\0")) return "한컴오피스 한셀 파일이에요 (확장자만 엑셀). 한셀에서 '다른 이름으로 저장 → Excel 통합 문서(.xlsx)'로 바꾼 뒤 열어 주세요.";
  if (/^(\xef\xbb\xbf)?\s*<(\?xml|!doctype html|html|table)/i.test(head)) return "웹 페이지(HTML)나 XML 스프레드시트로 저장된 표예요 (확장자만 엑셀). 엑셀에서 열어 .xlsx로 저장한 뒤 열어 주세요.";
  return null;
};

const readSheetFile = async (filePath) => {
  if (isOldSheetPath(filePath)) {
    // 이름만 .xls이고 속은 xlsx(zip)·한셀·HTML인 파일이 실제로 있다: 무엇인지 알려 준다
    let head = Buffer.alloc(0);
    try {
      const handle = await fs.promises.open(filePath, "r");
      try {
        const buffer = Buffer.alloc(512);
        const { bytesRead } = await handle.read(buffer, 0, 512, 0);
        head = buffer.subarray(0, bytesRead);
      } finally {
        await handle.close();
      }
    } catch {
      // 읽지 못하면 원래 안내
    }
    if (head[0] === 0x50 && head[1] === 0x4b) throw fileError("이름은 .xls이지만 속은 xlsx 파일이에요. 확장자를 .xlsx로 바꾸면 열 수 있어요.", "OLD_FORMAT");
    throw fileError(notZipReason(head) || OLD_FORMATS[extOf(filePath)], "OLD_FORMAT");
  }
  const format = formatOfPath(filePath);
  if (!format) throw fileError("xlsx·xlsm·csv·tsv 파일만 열 수 있어요.", "NOT_SHEET");
  const stat = await fs.promises.stat(filePath);
  if (stat.size > 200 * 1024 * 1024) throw fileError("200MB가 넘는 파일은 열 수 없어요.", "TOO_BIG");
  const bytes = await fs.promises.readFile(filePath);
  if (format === "xlsx" || format === "xlsm") {
    // zip은 PK로 시작한다. 암호 걸린 xlsx와 옛 xls(복합 문서)는 D0 CF 11 E0
    if (bytes[0] === 0xd0 && bytes[1] === 0xcf) throw fileError("암호가 걸린 파일이거나 이름만 xlsx인 옛 형식(.xls)이에요. 엑셀에서 암호를 풀거나 .xlsx로 다시 저장해 주세요.", "OLD_FORMAT");
    if (bytes[0] !== 0x50 || bytes[1] !== 0x4b) throw fileError(notZipReason(bytes) || "xlsx 파일이 아니에요.", "NOT_SHEET");
  }
  return new Uint8Array(bytes.buffer, bytes.byteOffset, bytes.byteLength);
};

/** 다 쓴 뒤 바꿔 넣는다 (쓰다가 꺼져도 원래 파일이 깨지지 않게) */
const writeFileSafely = async (filePath, bytes) => {
  const dir = path.dirname(filePath);
  const temp = path.join(dir, `.${path.basename(filePath)}.${process.pid}.tmp`);
  await fs.promises.writeFile(temp, bytes);
  try {
    await fs.promises.rename(temp, filePath);
  } catch (error) {
    // Windows에서 다른 프로그램(엑셀 등)이 파일을 쥐고 있으면 rename이 막힌다
    await fs.promises.rm(temp, { force: true });
    throw error;
  }
};

const describeSaveError = (error) => {
  if (error.code === "EBUSY" || error.code === "EPERM") return "다른 프로그램(엑셀 등)이 파일을 열고 있어서 저장하지 못했어요. 그 프로그램에서 닫은 뒤 다시 저장해 주세요.";
  if (error.code === "EACCES") return "이 폴더에 저장할 권한이 없어요.";
  if (error.code === "ENOSPC") return "디스크 공간이 모자라요.";
  return error.message || String(error);
};

module.exports = { SHEET_TYPES, SHEET_EXTENSIONS, describeSaveError, formatOfPath, isOldSheetPath, isSheetPath, readSheetFile, writeFileSafely };
