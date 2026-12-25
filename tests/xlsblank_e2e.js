// 엑셀로 받을 때 빈칸이 진짜 빈칸으로 저장되는지 (엑셀 덧셈·뺄셈 #VALUE! 방지)
// 실행: node tests/xlsblank_e2e.js (서버는 스스로 띄움)
const { chromium } = require("playwright");
const { spawn } = require("child_process"), path = require("path"), fs = require("fs");
const ROOT = path.resolve(__dirname, ".."), PORT = 9000 + Math.floor(Math.random() * 900), BASE = `http://127.0.0.1:${PORT}/`;
const ok = (c, m) => { if (!c) { console.error("FAIL:", m); process.exitCode = 1; } else console.log("ok:", m); };
(async () => {
  const srv = spawn("python3", ["-m", "http.server", String(PORT), "--bind", "127.0.0.1"], { cwd: ROOT, stdio: "ignore" });
  await new Promise((r) => setTimeout(r, 1200));
  try {
    // 엑셀을 만드는 화면은 모두 xlsblank.js 를 불러온다
    const pages = [...fs.readdirSync(ROOT), ...fs.readdirSync(path.join(ROOT, "gj")).map((f) => "gj/" + f)].filter((f) => f.endsWith(".html"));
    const use = pages.filter((f) => /<script src="[^"]*xlsx\.bundle\.js"/.test(fs.readFileSync(path.join(ROOT, f), "utf8")));
    const no = use.filter((f) => !/xlsx\.bundle\.js"( defer)?><\/script><script src="(\.\.\/)?js\/xlsblank\.js/.test(fs.readFileSync(path.join(ROOT, f), "utf8")));
    ok(use.length > 20 && !no.length, `엑셀 쓰는 화면 ${use.length}개 모두 적용 ${no.join()}`);
    const b = await chromium.launch(), p = await b.newPage({ acceptDownloads: true });
    for (const f of ["list.html", "gj/track.html", "monthly.html"]) {
      await p.goto(BASE + f); await p.waitForFunction(() => window.XLSX);
      ok(await p.evaluate(() => !!XLSX.__xlsblank), f + " 적용됨");
    }
    const mk = `(() => { const s = { border: { top: { style: "thin" } }, fill: { patternType: "solid", fgColor: { rgb: "FFFF00" } } };
      const ws = XLSX.utils.aoa_to_sheet([["품목", "수량", "STOCK", "비고"], ["가 & <나>", 5, { t: "s", v: "", s }, ""], ["다", 7, 0, "x"]]);
      const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "시트"); return wb; })()`;
    const look = (buf) => p.evaluate((b64) => {
      const z = XLSX.CFB.read(b64, { type: "base64" }), i = z.FullPaths.findIndex((x) => /worksheets\/sheet1\.xml$/.test(x));
      const wb = XLSX.read(b64, { type: "base64" });
      return { x: new TextDecoder().decode(new Uint8Array(z.FileIndex[i].content)), rows: XLSX.utils.sheet_to_json(wb.Sheets["시트"], { header: 1, defval: null }) };
    }, buf.toString("base64"));
    const check = (r, how) => {
      ok(!/t="str"><v><\/v>/.test(r.x) && /<c r="C2" s="\d+"\/>/.test(r.x), how + ": 빈칸은 진짜 빈칸 · 서식 유지");
      ok(r.rows[1][0] === "가 & <나>" && r.rows[1][1] === 5 && r.rows[1][2] === null && r.rows[2][2] === 0, how + ": 다른 값 그대로 · 0은 숫자 0");
    };
    check(await look(Buffer.from(await p.evaluate(`XLSX.write(${mk}, { type: "base64", bookType: "xlsx" })`), "base64")), "write base64");
    check(await look(Buffer.from(await p.evaluate(`Array.from(new Uint8Array(XLSX.write(${mk}, { type: "array", bookType: "xlsx" })))`))), "write array");
    const [d] = await Promise.all([p.waitForEvent("download"), p.evaluate(`XLSX.writeFile(${mk}, "한글 이름.xlsx")`)]);
    ok(d.suggestedFilename() === "한글 이름.xlsx", "파일 이름 " + d.suggestedFilename());
    check(await look(fs.readFileSync(await d.path())), "writeFile");
    await b.close();
  } catch (e) { console.error("FAIL:", e.message); process.exitCode = 1; } finally { srv.kill(); }
})();
