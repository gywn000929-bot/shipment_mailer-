// 수주 등록 확인: 주문서 ZIP → PDF 한번에 인쇄 (합성 파일로 확인)
// 실행: node tests/poprint_e2e.js [실제 ZIP 경로] (서버는 스스로 띄움. LIBS=node_modules 경로를 주면 CDN 대신 씀)
const { chromium } = require("playwright");
const { spawn } = require("child_process"), path = require("path"), fs = require("fs");
const ROOT = path.resolve(__dirname, ".."), PORT = 9000 + Math.floor(Math.random() * 900), BASE = `http://127.0.0.1:${PORT}/`;
const ok = (c, m) => { if (!c) { console.error("FAIL:", m); process.exitCode = 1; } else console.log("ok:", m); };
(async () => {
  const srv = spawn("python3", ["-m", "http.server", String(PORT), "--bind", "127.0.0.1"], { cwd: ROOT, stdio: "ignore" });
  await new Promise((r) => setTimeout(r, 1200));
  let b;
  try {
    b = await chromium.launch();
    const p = await b.newPage({ acceptDownloads: true }), errs = [];
    p.on("pageerror", (e) => errs.push(e.message));
    if (process.env.LIBS) for (const [re, f] of [[/xlsx\.bundle\.js$/, "xlsx-js-style/dist/xlsx.bundle.js"], [/jszip\.min\.js$/, "jszip/dist/jszip.min.js"], [/pdf-lib\.min\.js$/, "pdf-lib/dist/pdf-lib.min.js"]])
      await p.route(re, (r) => r.fulfill({ path: path.join(process.env.LIBS, f), contentType: "text/javascript" }));
    await p.goto(BASE + "check.html"); await p.waitForFunction(() => window.PDFLib && window.JSZip && window.XLSX);
    ok(!(await p.isVisible("#ppCard")), "PDF를 넣기 전에는 인쇄 칸이 안 보임");
    // 합성 ZIP: 쪽 너비로 순서를 확인한다. 이름 순서와 다르게 담는다
    const mk = await p.evaluate(async () => {
      const pdf = async (n, w) => { const d = await PDFLib.PDFDocument.create(); for (let i = 0; i < n; i++) d.addPage([w, 842]).drawText("x"); return d.save(); };
      const ws = XLSX.utils.aoa_to_sheet([["Order No", "Seq", "Item cd", "Unit", "Qty", "Item nm"], ["F5TEST-002", 1, "M1", "PCS", 100, "ABC"]]);
      const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "S");
      const z = new JSZip();
      z.file("폴더/주문서-10.pdf", await pdf(1, 510)); z.file("폴더/주문서-2.pdf", await pdf(3, 502)); z.file("주문서-3.pdf", await pdf(2, 503));
      z.file("__MACOSX/._주문서-2.pdf", "x"); z.file("깨진.pdf", "x"); z.file("주문서-2.xlsx", XLSX.write(wb, { type: "array", bookType: "xlsx" }));
      return { zip: await z.generateAsync({ type: "base64" }), xl: XLSX.write(wb, { type: "base64", bookType: "xlsx" }) };
    });
    const put = (name, b64) => p.setInputFiles("#files", { name, mimeType: "application/octet-stream", buffer: Buffer.from(b64, "base64") });
    await put("주문서.zip", mk.zip); await p.waitForSelector("#ppCard", { state: "visible" });
    ok(/PDF 3개 · 모두 6쪽/.test(await p.textContent("#ppSum")), "PDF 3개 6쪽");
    ok((await p.locator("#ppList td:first-child").allTextContents()).join() === "주문서-2.pdf,주문서-3.pdf,주문서-10.pdf", "번호 순서 2·3·10, 한글 이름");
    ok(/주문서 원본 1개/.test(await p.textContent("#chips")), "ZIP 안 엑셀은 주문서 원본으로 읽음");
    ok(/깨진\.pdf/.test(await p.textContent("#badFiles")), "깨진 PDF는 알림");
    const save = async () => {
      const [d] = await Promise.all([p.waitForEvent("download"), p.click("#ppSave")]);
      const w = await p.evaluate(async (x) => (await PDFLib.PDFDocument.load(x)).getPages().map((q) => q.getWidth()), fs.readFileSync(await d.path()).toString("base64"));
      return { name: d.suggestedFilename(), w: w.join() };
    };
    let s = await save();
    ok(s.w === "502,502,502,503,503,510" && s.name === "주문서-2 외 2건 인쇄용.pdf", "합친 PDF " + s.name);
    await p.check("#ppDuplex"); s = await save();
    ok(s.w === "502,502,502,502,503,503,510", "양면: 3쪽 주문서 뒤에 빈 쪽");
    await put("주문서.zip", mk.zip); await p.waitForTimeout(500);
    ok(/PDF 3개/.test(await p.textContent("#ppSum")), "같은 ZIP을 두 번 넣어도 3개");
    // 인쇄: iframe의 print가 한 번 불리는지
    await p.evaluate(() => { window.__n = 0; const g = Object.getOwnPropertyDescriptor(HTMLIFrameElement.prototype, "contentWindow"); Object.defineProperty(HTMLIFrameElement.prototype, "contentWindow", { get() { return this.id === "ppFrame" ? { focus() {}, print() { window.__n++; } } : g.get.call(this); } }); });
    await p.evaluate(() => Object.defineProperty(navigator, "pdfViewerEnabled", { get: () => true })); // 점검용 브라우저에는 PDF 보기가 없어 열림을 흉내 낸다
    await p.uncheck("#ppDuplex"); await p.click("#ppPrint"); await p.waitForSelector("#ppFrame", { state: "attached" });
    await p.evaluate(() => document.getElementById("ppFrame").onload()); await p.waitForFunction(() => window.__n > 0, null, { timeout: 8000 });
    ok((await p.evaluate(() => window.__n)) === 1, "한번에 인쇄 → 인쇄 창 한 번");
    await p.click("#btnClear"); ok(!(await p.isVisible("#ppCard")), "비우기");
    await put("주문서.xlsx", mk.xl); await p.waitForFunction(() => /주문서 원본 1개/.test(document.getElementById("chips").textContent));
    ok(!(await p.isVisible("#ppCard")), "엑셀만 넣으면 예전 그대로");
    if (process.argv[2]) {
      await p.click("#btnClear"); await p.setInputFiles("#files", process.argv[2]); await p.waitForSelector("#ppCard", { state: "visible" });
      console.log("실제 파일:", await p.textContent("#ppSum"), "|", await p.textContent("#chips"), "|", await p.textContent("#badFiles"));
      const [d] = await Promise.all([p.waitForEvent("download"), p.click("#ppSave")]); await d.saveAs("/tmp/real.pdf"); console.log(d.suggestedFilename());
      await p.screenshot({ path: "/tmp/check.png" });
    }
    ok(!errs.length, "오류 없음 " + errs.join());
  } catch (e) { console.error("FAIL:", e.message); process.exitCode = 1; } finally { if (b) await b.close(); srv.kill(); }
})();
