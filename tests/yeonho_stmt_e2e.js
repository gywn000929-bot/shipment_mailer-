// 연호 거래명세서 → 반장님 재고리스트 · 입고 파일 (yeonho.html 4번) 확인
// 실행: node tests/yeonho_stmt_e2e.js (서버는 스스로 띄움)
const { chromium } = require("playwright");
const { spawn } = require("child_process"), path = require("path");
const PORT = 8000 + Math.floor(Math.random() * 900), BASE = `http://127.0.0.1:${PORT}`;
const ok = (c, m) => { if (!c) { console.error("FAIL:", m); process.exitCode = 1; } else console.log("ok:", m); };
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
(async () => {
  const srv = spawn("python3", ["-m", "http.server", String(PORT), "--bind", "127.0.0.1"], { cwd: path.resolve(__dirname, ".."), stdio: "ignore" });
  await wait(1200);
  try {
  const b = await chromium.launch(), p = await b.newPage({ acceptDownloads: true }), errs = [];
  p.on("pageerror", (e) => errs.push(e.message));
  await p.goto(BASE + "/yeonho.html"); await p.waitForFunction(() => window.XLSX && typeof ysRead === "function");
  // 연호 거래명세서 모양: 페이지마다 머리줄 반복, 품명 앞 공백(nbsp), 비고 F2/F5, F2(긴급)
  const b64 = await p.evaluate(() => {
    const nb = "\u00a0\u00a0", H = ["No.", "품\u00a0명\u00a0및\u00a0규\u00a0격", "수\u00a0\u00a0량", "단\u00a0\u00a0가", "금\u00a0\u00a0액", "세\u00a0\u00a0액", "비\u00a0\u00a0고"];
    const aoa = [["거 래 명 세 서 (거래처용)"], ["작성일자"], [new Date(2026, 11, 14)], H,
      [1, nb + "25045HP-07A", 9000, 1, 1, 1, nb + " F2(12/10)"], [2, nb + "25045TP", 110000, 1, 1, 1, nb + " F2(12/14)"], [3, nb + "25045HP-07A", 15000, 1, 1, 1, nb + " F2(12/14)"],
      ["거 래 명 세 서 (거래처용)"], H,
      [1, nb + "25045TP", 110000, 1, 1, 1, nb + " F5(12/14)"], [2, nb + "YT396(J)", 60000, 1, 1, 1, nb + " F5(12/14)"], [3, nb + "SMH200-H05PR(BK)", 6000, 1, 1, 1, nb + " F2(긴급)"], [4, nb + "없는품목-1", 5, 1, 1, 1, nb + " F5(12/14)"],
      ["수량합계 310,005EA"]];
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), "Sheet1");
    return XLSX.write(wb, { type: "base64", bookType: "xlsx" });
  });
  await p.setInputFiles("#ysDrop input", { name: "연호 거래명세서.xlsx", mimeType: "application/octet-stream", buffer: Buffer.from(b64, "base64") });
  await p.waitForSelector("#ysDlS");
  const r = await p.evaluate(() => ({ s: ysStock(), i: ysInbound(), n: YS.items.length, d: YS.date && YS.date.getDate() }));
  ok(r.n === 7 && r.d === 14, "거래명세서 7줄 · 작성일자 14일");
  const S = Object.fromEntries(r.s.map((x) => [x.name, x]));
  ok(r.s.map((x) => x.name).join() === "25045HP-07A,25045TP,SMH200-H05PR(BK),YT396(J),없는품목-1", "재고 리스트 이름 순 · 같은 품목 합침");
  ok(S["25045HP-07A"].qty === 24000 && S["25045TP"].qty === 220000, "수량 합계 (공장 상관없이)");
  ok(S["25045TP"].box === "55,000 / 4B" && S["YT396(J)"].box === "20,000 / 3B" && S["25045HP-07A"].box === "", "터미널 박스단위 / 박스수");
  const I = r.i.rows.map((x) => [x.fac, x.cd, x.nm, x.qty].join("|"));
  ok(I.join(";") === ["F2|M020-006861|25045HP-07A|24000", "F2|M030-000631|25045TP|110000", "F2|M020-010030|SMH200-H05PR(BK)|6000",
    "F5|M030-000631|25045TP|110000", "F5|M030-003670|YT396J|60000", "F5||없는품목-1|5"].join(";"), "입고: 공장별 · ITEM CD · 대아 품목명 · 긴급도 F2 / " + I.join(";"));
  ok(r.i.miss.join() === "없는품목-1" && /ITEM CD를 못 찾은 품목 1개/.test(await p.textContent("#ysOut")), "못 찾은 품목 알림");
  const [d1] = await Promise.all([p.waitForEvent("download"), p.click("#ysDlS")]);
  ok(d1.suggestedFilename() === "연호_재고리스트_1214.xlsx", "재고 리스트 파일 이름 " + d1.suggestedFilename());
  p.once("dialog", (dg) => dg.accept());
  const [d2] = await Promise.all([p.waitForEvent("download"), p.click("#ysDlI")]);
  ok(d2.suggestedFilename() === "1214 연호.xlsx", "입고 파일 이름 " + d2.suggestedFilename());
  const head = await p.evaluate(() => { const ws = ysInboundWb().Sheets["연호입고"]; return XLSX.utils.sheet_to_json(ws, { header: 1 }).slice(0, 2); });
  ok(JSON.stringify(head) === JSON.stringify([["비 고", "ITEM CD", "MAKER", "열1", "ITEM NM", "요청", "입고수량"], [1060, "M020-006861", "연호", 3840, "25045HP-07A", 24000, 24000]]), "입고 파일 열 · 수주처 코드 1060 · 업체코드 3840");
  ok(!errs.length, "페이지 오류 없음 " + errs.join(" / "));
  await b.close();
  } catch (e) { console.error("FAIL:", e.message); process.exitCode = 1; } finally { srv.kill(); }
})();
