// AI가 볼 폴더 더하기 요청 (MCP 도구 request_folder_access → AI 통로 → 여기).
// 사용자가 앱 창의 확인 창에서 [허락]을 눌러야만 aiFolders에 더한다. 파일 경로를 주면 그 파일이 든 폴더를 묻는다.
const fs = require("node:fs");
const path = require("node:path");

const isInside = (folder, target) => {
  const relative = path.relative(folder, target);
  return relative === "" || (!!relative && !relative.startsWith("..") && !path.isAbsolute(relative));
};

const statOf = (target) => {
  try {
    return fs.statSync(target);
  } catch {
    return null;
  }
};

/**
 * 요청한 경로 → 물어볼 폴더. 폴더면 그대로, 파일(또는 아직 없는 시트 파일 이름)이면 그 폴더.
 * @returns {string}
 */
const folderOfRequest = (input) => {
  if (typeof input !== "string" || !input.trim()) throw Object.assign(new Error("path에 폴더나 파일 경로를 주세요."), { code: "BAD_PATH" });
  const raw = input.trim().replace(/^["']|["']$/g, "");
  if (!path.isAbsolute(raw)) throw Object.assign(new Error("path는 절대 경로로 주세요."), { code: "BAD_PATH" });
  const target = path.resolve(raw);
  const stat = statOf(target);
  if (stat?.isDirectory()) return target;
  if (stat?.isFile() || path.extname(target)) {
    const folder = path.dirname(target);
    if (statOf(folder)?.isDirectory()) return folder;
  }
  throw Object.assign(new Error(`그런 폴더가 없어요: ${target}`), { code: "BAD_PATH" });
};

const isCovered = (folders, folder) => folders.some((item) => typeof item === "string" && item && isInside(path.resolve(item), folder));

/**
 * @param {{ path: string, reason?: string, getFolders: () => string[], setFolders: (folders: string[]) => void, ask: ({ folder, reason }) => Promise<boolean> }} options
 *   ask: 사용자에게 묻는다 (true = 허락). 시험에서는 가짜를 준다
 * @returns {Promise<{ status: "already" | "granted" | "denied", folder: string }>}
 */
const requestFolderAccess = async ({ path: input, reason = "", getFolders, setFolders, ask }) => {
  const folder = folderOfRequest(input);
  if (isCovered(getFolders() || [], folder)) return { status: "already", folder };
  const why = String(reason || "").replace(/\s+/g, " ").trim().slice(0, 300);
  const allowed = await ask({ folder, reason: why });
  if (allowed !== true) return { status: "denied", folder };
  // 묻는 사이 사용자가 메뉴에서 폴더를 바꿨을 수 있으니 지금 목록에 더한다
  const latest = getFolders() || [];
  if (!isCovered(latest, folder)) setFolders([...latest, folder]);
  return { status: "granted", folder };
};

module.exports = { folderOfRequest, isCovered, requestFolderAccess };
