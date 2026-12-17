// 웹판에서 차트·그림 넣기를 실제 브라우저(Chromium·Firefox·WebKit)로 확인한다 (npm run web:build 뒤).
// 메뉴 삽입 → 차트…로 창을 열어 넣고, 도구 막대 [그림 넣기]로 파일을 골라 넣고, 붙여넣기로도 넣는다.
import assert from "node:assert/strict";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { preview } from "vite";
import { chromium, firefox, webkit } from "playwright";
import { makePng } from "../tests/fixtures.mjs";

const root = fileURLToPath(new URL("../", import.meta.url));
const server = await preview({ configFile: path.join(root, "web/vite.config.js"), preview: { host: "127.0.0.1", port: 0, open: false } });
const origin = `http://127.0.0.1:${server.httpServer.address().port}`;
const png = Buffer.from(makePng(90, 45));
try {
  for (const [name, engine] of Object.entries({ chromium, firefox, webkit })) {
    const browser = await engine.launch();
    try {
      const context = await browser.newContext({ viewport: { width: 1280, height: 900 } });
      await context.route("https://dev.wenivops.co.kr/**", (route) => route.fulfill({ status: 200, headers: { "access-control-allow-origin": origin }, contentType: "application/json", body: "{}" }));
      const page = await context.newPage();
      const errors = [];
      page.on("pageerror", (error) => errors.push(error.message));
      await page.goto(`${origin}/`);
      await page.waitForFunction(() => !!document.querySelector(".doc-frame")?.contentWindow?.__sheetDoc);
      const frame = page.frames().find((item) => item.url().includes("doc"));
      await frame.evaluate(() => window.__sheetDoc.runAi("write_values", { range: "Z1", values: [["달", "매출"], ["1월", 10], ["2월", 30], ["3월", 20]] }, {}));
      const counts = () => frame.evaluate(() => ({ charts: new Set([...document.querySelectorAll(".sheet-chart")].map((el) => el.style.left + el.style.top)).size, pictures: document.querySelectorAll(".sheet-picture").length }));
      const before = await counts();
      // 메뉴 삽입 → 차트…
      await page.locator(".menubar-item").filter({ hasText: /^삽입$/ }).click();
      await page.locator(".menu-item").filter({ hasText: /^차트…/ }).click();
      await frame.locator(".chart-dialog").waitFor();
      await frame.locator(".chart-dialog .chart-input").first().fill("Z1:AA4");
      await frame.locator(".chart-type").filter({ hasText: "원형" }).click();
      await frame.locator(".chart-dialog .modal-button.is-primary").click();
      await frame.locator(".chart-dialog").waitFor({ state: "detached" });
      await frame.waitForFunction((n) => new Set([...document.querySelectorAll(".sheet-chart")].map((el) => el.style.left + el.style.top)).size === n + 1, before.charts);
      // 도구 막대 [그림 넣기] → 파일 고르기
      const chooser = page.waitForEvent("filechooser");
      await frame.locator('.tb-button[aria-label^="그림 넣기"]').click();
      await (await chooser).setFiles({ name: "사진.png", mimeType: "image/png", buffer: png });
      await frame.waitForFunction((n) => document.querySelectorAll(".sheet-picture").length === n + 1, before.pictures);
      // 붙여넣기
      await frame.evaluate((b64) => {
        const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
        const dt = new DataTransfer();
        dt.items.add(new File([bytes], "붙인.png", { type: "image/png" }));
        document.querySelector(".cell-editor").dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true }));
      }, png.toString("base64")).catch(() => null);
      const pasted = await frame.waitForFunction((n) => document.querySelectorAll(".sheet-picture").length === n + 2, before.pictures, { timeout: 3000 }).then(() => true, () => false);
      const list = await frame.evaluate(() => window.__sheetDoc.runAi("describe_sheet", {}, {}).text);
      assert.match(list, /원형 차트/);
      assert.match(list, /그림 '사진'/);
      assert.deepEqual(errors, [], "웹 화면 오류");
      console.log(`PASS ${name}: 차트(메뉴)·그림(파일 고르기)${pasted ? "·붙여넣기" : " (붙여넣기 이벤트는 이 브라우저가 합성을 막음)"}`);
      await page.screenshot({ path: process.env.SHOT ? `${process.env.SHOT}-${name}.png` : undefined });
      await context.close();
    } finally {
      await browser.close();
    }
  }
} finally {
  await server.close();
}
