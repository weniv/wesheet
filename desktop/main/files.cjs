// 시트 파일(xlsx·xlsm·csv·tsv) 읽고 쓰기 (메인 프로세스).
// 파일을 풀고 고치고 묶는 일은 시트 화면이 하고(desktop/xlsx), 여기서는 형식을 가려 바이트만 읽고 쓴다.
const fs = require("node:fs");
const path = require("node:path");
const crypto = require("node:crypto");
const { execFile } = require("node:child_process");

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
  const result = new Uint8Array(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  // 읽기 전에 잰 크기·수정 시각: 저장할 때 그 사이 다른 프로그램이 고쳤는지 비교한다 (IPC로는 넘어가지 않는다)
  Object.defineProperty(result, "stamp", { value: { size: stat.size, mtimeMs: stat.mtimeMs }, enumerable: false });
  return result;
};

/** 열 때·저장 때 파일의 크기와 수정 시각 (다른 프로그램이 고쳤는지 알아보는 표) */
const stampOf = async (filePath) => {
  const stat = await fs.promises.stat(filePath);
  return { size: stat.size, mtimeMs: stat.mtimeMs };
};
const sameStamp = (a, b) => !!a && !!b && a.size === b.size && a.mtimeMs === b.mtimeMs;

// Windows는 다른 프로그램이 대상 파일을 잠깐 읽는 중이면 바꿔치기를 EPERM·EBUSY로 거절한다. 짧게 다시 해 본다.
const renameWithRetry = async (from, to) => {
  for (let attempt = 0; ; attempt++) {
    try {
      return await fs.promises.rename(from, to);
    } catch (error) {
      if (process.platform !== "win32" || !["EPERM", "EACCES", "EBUSY"].includes(error.code) || attempt >= 8) throw error;
      await new Promise((resolve) => setTimeout(resolve, Math.min(10 * 2 ** attempt, 100)));
    }
  }
};

// rclone(WinFsp)으로 붙인 드라이브(위니브 드라이브 W: 등)는 있는 파일 위로의 rename을 Windows에는
// 성공이라 알리고 속으로는 실패해, 몇 초 뒤 옛 내용이 서버에 올라가 저장이 되돌아간다(2026-11-23 W:의 계약서, wedocs에서 겪음).
// 그래서 NTFS·ReFS 로컬 디스크가 아닌 곳에서는 원본을 옆 이름으로 비킨 뒤 빈 자리로 rename한다.
const LOCAL_ATOMIC_FORMATS = new Set(["NTFS", "REFS"]);
const replaceModes = new Map();
const replaceModeOf = (target) => {
  const forced = process.env.WESHEET_REPLACE_MODE;
  if (forced === "swap" || forced === "rename") return Promise.resolve(forced);
  if (process.platform !== "win32") return Promise.resolve("rename");
  const root = path.parse(path.resolve(target)).root;
  // UNC 경로(\\server\share\)는 드라이브 정보를 묻지 않고 안전한 쪽을 쓴다
  if (!/^[a-z]:\\$/i.test(root)) return Promise.resolve("swap");
  const key = root.toUpperCase();
  if (!replaceModes.has(key)) {
    replaceModes.set(
      key,
      new Promise((resolve) => {
        const script = `$d=[IO.DriveInfo]::new('${key}'); [string]$d.DriveType + '|' + $d.DriveFormat`;
        execFile("powershell.exe", ["-NoProfile", "-NonInteractive", "-Command", script], { timeout: 5000, windowsHide: true }, (error, stdout) => {
          const [type, format] = String(stdout || "").trim().split("|");
          resolve(!error && type === "Fixed" && LOCAL_ATOMIC_FORMATS.has(String(format).toUpperCase()) ? "rename" : "swap");
        });
      })
    );
  }
  return replaceModes.get(key);
};

const randomName = (ext) => `.wesheet-${crypto.randomBytes(6).toString("hex")}.${ext}`;

/** 원본을 옆으로 비키고 빈 자리로 바꿔 넣는다. 둘째 rename이 실패하면 비킨 원본을 되돌린다 */
const swapReplacing = async (from, to) => {
  const aside = path.join(path.dirname(to), randomName("old"));
  let moved = false;
  try {
    await renameWithRetry(to, aside);
    moved = true;
  } catch (error) {
    if (error.code !== "ENOENT") throw error;
  }
  try {
    await renameWithRetry(from, to);
  } catch (error) {
    if (moved) await renameWithRetry(aside, to).catch(() => {});
    throw error;
  }
  if (moved) await fs.promises.rm(aside, { force: true }).catch(() => {});
};

const replaceFile = async (from, to) => ((await replaceModeOf(to)) === "swap" ? swapReplacing(from, to) : renameWithRetry(from, to));

const writeAtomic = async (filePath, bytes, { expected } = {}) => {
  // 임시 이름은 짧은 무작위 값이라 긴 파일 이름도 되고, 같은 곳에 동시에 써도 겹치지 않는다
  const temp = path.join(path.dirname(filePath), randomName("tmp"));
  try {
    await fs.promises.writeFile(temp, bytes, { flag: "wx" });
    if (expected) {
      let current = null;
      try {
        current = await stampOf(filePath);
      } catch (error) {
        if (error.code !== "ENOENT") throw error;
      }
      // 열었던 파일이 없어졌으면 그 자리에 다시 만든다. 있는데 달라졌으면 덮어쓰지 않는다
      if (current && !sameStamp(expected, current)) throw fileError("다른 프로그램에서 이 파일을 고쳤어요.", "FILE_CHANGED");
    }
    // 읽기 전용 파일은 교체 방식(rename·swap)과 상관없이 덮어쓰지 않는다 (swap은 막힘 없이 성공해 읽기 전용 표시까지 없앤다)
    try {
      const existing = await fs.promises.stat(filePath);
      if (!(existing.mode & 0o200)) throw Object.assign(new Error("읽기 전용 파일이에요."), { code: "EPERM" });
    } catch (error) {
      if (error.code !== "ENOENT") throw error;
    }
    await replaceFile(temp, filePath);
    // 저장 직후 다시 읽어 크기를 확인한다 (속으로 실패하는 드라이브를 잡는다)
    const written = await fs.promises.stat(filePath);
    if (written.size !== bytes.length) throw fileError("저장한 파일의 크기가 달라요. 드라이브 연결을 확인하고 다시 저장해 주세요.", "VERIFY_FAILED");
  } catch (error) {
    await fs.promises.rm(temp, { force: true }).catch(() => {});
    throw error;
  }
};

const pendingWrites = new Map();
/**
 * 다 쓴 뒤 바꿔 넣는다 (쓰다가 꺼져도 원래 파일이 깨지지 않게). 같은 파일에 대한 저장은 차례로 한다.
 * @param {{ expected?: { size: number, mtimeMs: number } }} [options] expected가 있고 파일이 그 표와 다르면 FILE_CHANGED
 */
const writeFileSafely = (filePath, bytes, options = {}) => {
  const resolved = path.resolve(filePath);
  const key = process.platform === "win32" ? resolved.toLowerCase() : resolved;
  const result = (pendingWrites.get(key) || Promise.resolve()).catch(() => {}).then(() => writeAtomic(resolved, bytes, options));
  pendingWrites.set(key, result);
  return result.finally(() => {
    if (pendingWrites.get(key) === result) pendingWrites.delete(key);
  });
};

/** 저장 오류를 쉬운 말로 (EPERM은 읽기 전용인지 파일을 살펴 가린다) */
const describeSaveError = async (error, filePath = "") => {
  if (error.code === "FILE_CHANGED") return "다른 프로그램에서 이 파일을 고쳤어요. 다른 이름으로 저장하면 두 내용을 모두 남길 수 있어요.";
  if (error.code === "EBUSY" || error.code === "EPERM") {
    if (filePath) {
      try {
        const stat = await fs.promises.stat(filePath);
        if (!(stat.mode & 0o200)) return "읽기 전용 파일이라 저장하지 못했어요. 파일 속성에서 '읽기 전용'을 풀거나 다른 이름으로 저장해 주세요.";
      } catch {
        // 상태를 못 읽으면 아래 안내
      }
    }
    return "다른 프로그램(엑셀 등)이 파일을 열고 있어서 저장하지 못했어요. 그 프로그램에서 닫은 뒤 다시 저장해 주세요.";
  }
  if (error.code === "EACCES") return "이 폴더에 저장할 권한이 없어요.";
  if (error.code === "ENOSPC") return "디스크 공간이 모자라요.";
  if (error.code === "ENOENT") return "저장할 폴더를 찾지 못했어요. 폴더가 지워졌거나 드라이브 연결이 끊겼는지 확인해 주세요.";
  if (error.code === "ENAMETOOLONG") return "파일 이름이나 경로가 너무 길어요. 더 짧은 이름으로 저장해 주세요.";
  return error.message || String(error);
};

module.exports = { SHEET_TYPES, SHEET_EXTENSIONS, describeSaveError, formatOfPath, isOldSheetPath, isSheetPath, readSheetFile, sameStamp, stampOf, writeFileSafely };
