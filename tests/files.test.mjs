// 저장 파일 층(desktop/main/files.cjs): 바꿔 넣기 방식, 같은 파일 동시 저장, 임시 파일 잔재, 열린 뒤 바뀐 파일, 오류 안내
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import test from "node:test";
import { createRequire } from "node:module";

const require = createRequire(import.meta.url);
const { writeFileSafely, readSheetFile, stampOf, describeSaveError } = require("../desktop/main/files.cjs");

const tempDir = (t) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "wesheet-files-"));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  return dir;
};
const withMode = (t, mode) => {
  const before = process.env.WESHEET_REPLACE_MODE;
  process.env.WESHEET_REPLACE_MODE = mode;
  t.after(() => {
    if (before === undefined) delete process.env.WESHEET_REPLACE_MODE;
    else process.env.WESHEET_REPLACE_MODE = before;
  });
};
const leftovers = (dir, keep) => fs.readdirSync(dir).filter((name) => name !== keep);

for (const mode of ["rename", "swap"]) {
  test(`저장(${mode} 방식): 원본을 새 내용으로 바꾸고 찌꺼기를 남기지 않는다`, async (t) => {
    withMode(t, mode);
    const dir = tempDir(t);
    const file = path.join(dir, "a.csv");
    fs.writeFileSync(file, "old");
    await writeFileSafely(file, Buffer.from("새 내용"));
    assert.equal(fs.readFileSync(file, "utf8"), "새 내용");
    assert.deepEqual(leftovers(dir, "a.csv"), []);
    // 없는 파일도 새로 만든다
    const fresh = path.join(dir, "b.csv");
    await writeFileSafely(fresh, Buffer.from("x"));
    assert.equal(fs.readFileSync(fresh, "utf8"), "x");
    assert.deepEqual(leftovers(dir, "a.csv").sort(), ["b.csv"]);
  });
}

test("swap 방식에서 바꿔 넣기가 실패하면 원본이 그대로 돌아온다", async (t) => {
  withMode(t, "swap");
  const dir = tempDir(t);
  const file = path.join(dir, "a.csv");
  fs.writeFileSync(file, "원본");
  const original = fs.promises.rename;
  let calls = 0;
  fs.promises.rename = async (from, to) => {
    calls += 1;
    if (calls === 2) throw Object.assign(new Error("boom"), { code: "EIO" });
    return original(from, to);
  };
  try {
    await assert.rejects(writeFileSafely(file, Buffer.from("새")), { code: "EIO" });
  } finally {
    fs.promises.rename = original;
  }
  assert.equal(fs.readFileSync(file, "utf8"), "원본");
  assert.deepEqual(leftovers(dir, "a.csv"), []);
});

test("같은 파일에 동시에 저장해도 오류 없이 차례로 끝나고 마지막 내용이 남는다", async (t) => {
  const dir = tempDir(t);
  const file = path.join(dir, "a.csv");
  await Promise.all([writeFileSafely(file, Buffer.from("첫째")), writeFileSafely(file, Buffer.from("둘째"))]);
  assert.equal(fs.readFileSync(file, "utf8"), "둘째");
  assert.deepEqual(leftovers(dir, "a.csv"), []);
});

test("임시 이름이 짧아서 긴 파일 이름도 저장된다", async (t) => {
  const dir = tempDir(t);
  const file = path.join(dir, `${"가".repeat(80)}.csv`); // 240바이트쯤, 255 이하
  await writeFileSafely(file, Buffer.from("ok"));
  assert.equal(fs.readFileSync(file, "utf8"), "ok");
});

test("쓰기에 실패해도 임시 파일이 남지 않는다", async (t) => {
  const dir = tempDir(t);
  const file = path.join(dir, "a.csv");
  fs.mkdirSync(file); // 폴더 위로는 바꿔 넣을 수 없다
  await assert.rejects(writeFileSafely(file, Buffer.from("x")));
  assert.deepEqual(leftovers(dir, "a.csv"), []);
});

test("열 때 재 둔 표와 달라진 파일은 덮어쓰지 않고 FILE_CHANGED로 멈춘다", async (t) => {
  const dir = tempDir(t);
  const file = path.join(dir, "a.csv");
  fs.writeFileSync(file, "열었을 때");
  const bytes = await readSheetFile(file);
  assert.ok(bytes.stamp);
  // 변하지 않았으면 저장된다
  await writeFileSafely(file, Buffer.from("내가 고침"), { expected: bytes.stamp });
  // 다른 프로그램이 고쳤다
  fs.writeFileSync(file, "다른 프로그램이 고침 (길이가 다르다)");
  await assert.rejects(writeFileSafely(file, Buffer.from("또 고침"), { expected: bytes.stamp }), { code: "FILE_CHANGED" });
  assert.equal(fs.readFileSync(file, "utf8"), "다른 프로그램이 고침 (길이가 다르다)");
  assert.deepEqual(leftovers(dir, "a.csv"), []);
  // 새 표를 쥐면 다시 저장된다
  await writeFileSafely(file, Buffer.from("덮어씀"), { expected: await stampOf(file) });
  assert.equal(fs.readFileSync(file, "utf8"), "덮어씀");
});

test("같은 크기로 고쳐져 수정 시각만 달라져도 알아본다", async (t) => {
  const dir = tempDir(t);
  const file = path.join(dir, "a.csv");
  fs.writeFileSync(file, "aaaa");
  const stamp = await stampOf(file);
  fs.writeFileSync(file, "bbbb");
  const later = new Date(Date.now() + 5000);
  fs.utimesSync(file, later, later);
  await assert.rejects(writeFileSafely(file, Buffer.from("cccc"), { expected: stamp }), { code: "FILE_CHANGED" });
});

test("열었던 파일이 지워졌으면 같은 자리에 다시 만든다", async (t) => {
  const dir = tempDir(t);
  const file = path.join(dir, "a.csv");
  fs.writeFileSync(file, "x");
  const stamp = await stampOf(file);
  fs.rmSync(file);
  await writeFileSafely(file, Buffer.from("다시"), { expected: stamp });
  assert.equal(fs.readFileSync(file, "utf8"), "다시");
});

test("저장 오류 안내: 없는 폴더·읽기 전용·너무 긴 이름", async (t) => {
  assert.match(await describeSaveError({ code: "ENOENT" }), /폴더를 찾지 못했어요/);
  assert.match(await describeSaveError({ code: "ENAMETOOLONG" }), /너무 길어요/);
  assert.match(await describeSaveError({ code: "FILE_CHANGED" }), /다른 프로그램에서 이 파일을 고쳤어요/);
  const dir = tempDir(t);
  const file = path.join(dir, "ro.csv");
  fs.writeFileSync(file, "x");
  fs.chmodSync(file, 0o444);
  assert.match(await describeSaveError({ code: "EPERM" }, file), /읽기 전용/);
  fs.chmodSync(file, 0o666);
  assert.match(await describeSaveError({ code: "EPERM" }, file), /다른 프로그램\(엑셀 등\)/);
});

for (const mode of ["rename", "swap"]) {
  test(`2차 R2: 읽기 전용 파일은 ${mode} 방식에서도 덮어쓰지 않고 EPERM으로 거절한다`, async (t) => {
    withMode(t, mode);
    const dir = tempDir(t);
    const file = path.join(dir, "ro.csv");
    fs.writeFileSync(file, "원본");
    fs.chmodSync(file, 0o444);
    try {
      await assert.rejects(writeFileSafely(file, Buffer.from("새")), { code: "EPERM" });
    } finally {
      fs.chmodSync(file, 0o666);
    }
    assert.equal(fs.readFileSync(file, "utf8"), "원본");
    assert.deepEqual(leftovers(dir, "ro.csv"), []);
  });
}
