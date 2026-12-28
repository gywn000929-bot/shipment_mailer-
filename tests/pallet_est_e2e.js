// 이번 주 파렛트 예상 확인 (지어낸 자료). 실행: 저장소 루트에서  LC_ALL=C.UTF-8 node tests/pallet_est_e2e.js
const { chromium } = require("playwright");
const { spawn } = require("child_process");
const path = require("path");
const ROOT = path.resolve(__dirname, ".."), PORT = 8000 + Math.floor(Math.random() * 900), BASE = `http://127.0.0.1:${PORT}/`;
const must = (ok, msg) => { if (!ok) throw new Error(msg); console.log("  ✓ " + msg); };
const XL = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

(async () => {
  const srv = spawn("python3", ["-m", "http.server", String(PORT), "--bind", "127.0.0.1"], { cwd: ROOT, stdio: "ignore" });
  for (let i = 0; i < 50; i++) { try { if ((await fetch(BASE)).ok) break; } catch (e) {} await new Promise((r) => setTimeout(r, 100)); }
  const browser = await chromium.launch(), errs = [];
  try {
    const ctx = await browser.newContext({ locale: "ko-KR", timezoneId: "Asia/Seoul" }), files = {};
    await ctx.route(/pretendard|fonts\./, (r) => r.fulfill({ body: "", contentType: "text/css" }));
    await ctx.route("**/weeklist/**", (r) => {   // 올라가 있는 지난주 리스트 1개
      const u = r.request().url();
      if (/history\/index\.json/.test(u) && files.old) return r.fulfill({ json: [{ wk: "2026-12-14", name: "지난.xlsx", at: "2026-12-14T00:00:00Z", file: "history/2026-12-14.xlsx" }] });
      if (/2026-12-14\.xlsx/.test(u) && files.old) return r.fulfill({ body: files.old, contentType: XL });
      return r.fulfill({ status: 404, body: "" });
    });
    ctx.on("page", (p) => p.on("pageerror", (e) => errs.push(e.message)));
    const k = await ctx.newPage(); await k.goto(BASE + "pallet.html?who=kim"); await k.waitForSelector("#palGrid tr");
    must(!(await k.isVisible("#peCard")), "계장님 화면에는 예상 칸이 안 보임");

    const make = (sheets) => k.evaluate((S) => { const wb = XLSX.utils.book_new(); for (const [n, r] of S) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(r), n); return XLSX.write(wb, { type: "base64", bookType: "xlsx" }); }, sheets).then((b) => Buffer.from(b, "base64"));
    const list = (etd, want) => { const rows = [["Fac", "ITEM CD", "MAKER", "ITEM NM", etd, "ETD 26-FEB-27", "거래처명(매칭)"]]; let i = 0; for (const [v, n, q, mk] of want) for (let j = 0; j < n; j++) rows.push(["F1", `M020-9${String(i++).padStart(5, "0")}`, mk || "X", "T" + i, q, 0, v]); rows.push(["F1", "M020-999999", "X", "이번 주 아님", 0, 999, "태양기전"]); return make([["선박", rows]]); };
    files.old = await list("ETD 18-DEC-26", [["태양기전", 10, 1000], ["반도기전(김해)", 4, 1000]]);
    const now = await list("ETD 25-DEC-26", [["태양기전", 20, 1000], ["반도기전(김해)", 6, 1000], [-38000, 1, 100, "MOLEX"], ["대아산업", 1, 35000], ["주식회사 번영하이테크", 2, 10], ["러버원", 1, 5], ["JST", 3, 100], ["연호엠에스", 2, 50]]);
    const wk = (n, r) => [n, [["", "", "", "", "", "DATE", 1], ["VENDER", "MON", "TUE", "WED", "THU", "FRI", "TOTAL"], ...r, ["TTL", 99, 99, 99, 99, 99, 99]]];
    const form = await make([wk("20261221", [["태양기전", 50]]), wk("20261214", [["태양기전", 2, 3], ["반도기전 김해  ", "약 2 P/T"], ["번영하이테크", 0.5]]), wk("20261207", [["반도기전 진영 ", 3], ["번영하이테크", 0.5]]), wk("20261201", [["번영하이테크", "", "13R"], ["반도기전 진영 ", "1&8B"]]), wk("20261124", [["번영하이테크", "8R"]]), wk("20261117", [["번영하이테크", "4 Roll"]]), wk("20261110", [["번영하이테크", "9R"]])]);

    const p = await ctx.newPage(); await p.goto(BASE + "pallet.html"); await p.waitForSelector("#peCard:visible");
    const cells = await p.evaluate(() => ["3", "0.5 P/T", "8B", "B", "1&8B", "1(37B)", "13R", "4 Roll", "미정", "*", ""].map(peCell).map((x) => x && [x.p, x.r].join()));
    must(cells.join("|") === "3,0|0.5,0|0.2,0|0.25,0|1.2,0|1,0|0,13|0,4|||", "양식 칸 읽기 (3 · 0.5 · 8B · B · 1&8B · 13R · 4 Roll · 미정)");
    must((await p.evaluate(() => ["번영하이테크", "하이테크전자부품", "이테크", "(주)더콘아이엔티엘 [4360]", "한림전자 / TSE(티에스이)", "멕텍"].map(peName).join())) === "번영하이테크,하이테크,이테크,더콘,한림,엠이시시스텍", "리스트 거래처명과 양식 업체명을 맞춤");
    await p.setInputFiles("#peForm", { name: "양식.xlsx", mimeType: XL, buffer: form }); await p.waitForFunction(() => /7주/.test($("peHistInfo").textContent));
    await p.waitForFunction(() => !!store.get("pallet_vol_v1", {})["20261214"]);
    await p.setInputFiles("#peList", { name: "이번 주.xlsx", mimeType: XL, buffer: now }); await p.waitForSelector("#peGrid");
    const R = await p.evaluate(() => Object.fromEntries(peRows().map((r) => [r.name, r.e && r.e.n + r.e.u])));
    must(R["태양기전"] === "10p", "품목 10개에 5 P/T였으면 20개는 10 P/T (예상하는 주의 기록 50은 안 씀)");
    must(R["반도기전 김해"] === "3p", "김해: 4개에 2 P/T → 6개는 3 P/T");
    must(R["반도기전 진영"] === "2p", "업체 칸이 숫자인 줄은 MAKER로 찾고, 물량이 없으면 최근 기록의 가운데 값");
    must(R["대아산업"] === "35r", "대아산업은 1,000 = 1롤"); must(R["번영하이테크"] === "0.5p", "단위는 최근 3번에 쓴 것(파렛트)");
    must(R["연호"] === null && /기록이 없어 합계에서 뺀 업체 1곳/.test(await p.innerText("#peSum")), "기록 없는 업체는 지어내지 않고 따로 알림");
    must(/내 업체 약 15\.5 P\/T \+ 35롤/.test(await p.innerText("#peSum")), "합계: 파렛트와 롤을 따로");
    must(!("러버원" in R) && !("JST" in R) && !/계장님|JST|러버원/.test(await p.innerText("#peOut")) && !/JST|러버원/.test(await p.evaluate(() => peText())), "계장님 업체와 모르는 업체는 표·복사에 안 나옴");
    must(/적은 값/.test(await p.innerText("#peGrid")), "그 주에 적은 값이 있으면 나란히 보임");
    await p.reload(); await p.waitForFunction(() => /7주/.test($("peHistInfo").textContent)); must(true, "양식 기록은 다시 열어도 기억");
    must(!errs.length, "화면 오류 없음 " + errs.join(" / "));
    console.log("모두 통과");
  } finally { await browser.close(); srv.kill(); }
})().catch((e) => { console.error("실패:", e.message); process.exit(1); });
