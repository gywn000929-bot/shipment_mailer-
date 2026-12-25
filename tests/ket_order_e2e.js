// KET 발주서 만들기 · 검사 (js/ket-order.js, ket-order.html) 확인. 품목 · 코드 · 수량은 모두 지어낸 값이다.
// 실행: 저장소 루트에서  LC_ALL=C.UTF-8 node tests/ket_order_e2e.js   (CDN이 막힌 곳은 XLSX_LOCAL=…/xlsx.bundle.js)
const { chromium } = require("playwright");
const { spawn } = require("child_process");
const fs = require("fs"), os = require("os"), path = require("path");
const K = require("../js/ket-order.js");
const ROOT = path.resolve(__dirname, ".."), PORT = 8000 + Math.floor(Math.random() * 900), BASE = `http://127.0.0.1:${PORT}/`;
const must = (ok, msg) => { if (!ok) throw new Error(msg); console.log("  ✓ " + msg); };
const HD = ["순번", "자재번호", "업체코드", "인도처코드", "수량", "PO", "납품요청일", null, "※ 안내 1"];
const table = (items, o = {}) => [HD, ...items.map(([name, qty, no], i) => [no || i + 1, name, 111, o.dc || 111, qty, o.po || "태국1(12/16~1/15)", o.due || 20270115, null, i ? null : "※ 안내 2"]), [items.length + 1, null, 111, 111, null]];
const types = (r, lv) => r.issues.filter((x) => x.lv === lv && !x.unknown).map((x) => `${x.type}:${x.idx.length}`).join(" ");

(async () => {
  console.log("1) 계산");
  const P = (rows, n) => K.parseSheet(rows, n), U = { AA1: 1000, AA2: 500, AB1: 2000, ZZ9: 1000 };
  const p5 = P(table([["AA1", 3000], ["AA2", 500], ["AB1", 4000]]), "대아홀딩스 12월 16일 5차 발주서 1공장.xls");
  must(p5.lines.length === 3 && p5.recv === "2026-12-16" && p5.due === "2027-01-15" && p5.fac === 1 && p5.cha === 5, "발주서 읽기 (해 넘김 · 빈 줄 제외)");
  must(P(table([["AA1", 1000]]), "대아홀딩스 12월 21일 8차 발주서 (2공장).xls").fac === 2, "파일 이름 (2공장)도 읽음");
  must(!K.check(p5, [], U, {}).issues.length, "정상 발주서는 지적 없음");
  const p6 = P(table([["ZZ9", 1000], ["AA2", 500, 78], ["AB1", 4000, 79]]), "대아홀딩스 12월 16일 6차 발주서 1공장.xls"), r6 = K.check(p6, [p5, p6], U, {});
  must(types(r6, "bad") === "중복:2" && types(r6, "warn") === "순번:1 정렬:1", "이전 차수에서 남은 줄: 중복 2줄, 순번 · 정렬도 표시");
  must(!K.check(p5, [p6], U, {}).issues.length, "뒤 차수와는 비교하지 않음");
  const p4 = P(table([["AA1", 3000]], { po: "태국1(12/16~12/30)", due: 20261230 }), "대아홀딩스 12월 16일 4차 발주서 1공장.xls");
  must(!K.check(p5, [p4], U, {}).issues.length, "품목 · 수량이 같아도 납품요청일이 다르면 중복 아님");
  must(types(K.check(P(table([["AA1", 5000]]), "12월 16일 6차 1공장"), [p5], U, {}), "warn") === "중복:1", "같은 납품요청일에 수량만 다르면 눈으로 확인");
  must(types(K.check(P(table([["AA1", 1500], ["AA1", 1000]]), "x"), [], U, {}), "bad") === "중복:2 최소 수량:1", "파일 안 중복 · 포장단위 안 맞음");
  must(K.check(P(table([["모름1", 7]]), "x"), [], U, {}).issues[0].unknown, "포장단위를 모르면 통과로 치지 않고 알림");
  must(types(K.check(P(table([["AA1", 1000]], { due: 20270131 }), "x"), [], U, {}), "bad") === "납품요청일:1", "납품요청일 ≠ PO 납기일");
  must(types(K.check(P(table([["AA1", 1000]], { due: 20270230 }), "x"), [], U, {}), "bad") === "납품요청일:1", "없는 날짜");
  must(types(K.check(P(table([["AA1", 1000]], { po: "태국1(12/16~12/20)", due: 20261220 }), "x"), [], U, {}), "warn") === "납품요청일:1", "접수일에서 1주 안이면 확인");
  must(types(K.check(P(table([["AA1", 1000]], { dc: 222 }), "12월 16일 6차 1공장"), [], U, { 1: { vc: "111", dc: "111" } }), "bad") === "코드:1", "인도처코드가 다른 공장 것");
  must(JSON.stringify(K.parseUnits([["제목"], ["No", "품목명△", "포장단위수량"], [1, " aa1 ", 1000], [2, "AA9", 0]])) === '{"AA1":1000}', "포장단위 읽기 (0은 모름)");

  console.log("2) 화면");
  const srv = spawn("python3", ["-m", "http.server", String(PORT), "--bind", "127.0.0.1"], { cwd: ROOT, stdio: "ignore" });
  for (let i = 0; i < 50; i++) { try { if ((await fetch(BASE)).ok) break; } catch (e) {} await new Promise((r) => setTimeout(r, 100)); }
  const browser = await chromium.launch(), errs = [];
  try {
    const ctx = await browser.newContext({ locale: "ko-KR", timezoneId: "Asia/Seoul", acceptDownloads: true });
    await ctx.route(/pretendard|fonts\./, (r) => r.fulfill({ body: "", contentType: "text/css" }));
    if (process.env.XLSX_LOCAL) await ctx.route("**/xlsx.bundle.js", (r) => r.fulfill({ path: process.env.XLSX_LOCAL, contentType: "text/javascript" }));
    ctx.on("page", (p) => p.on("pageerror", (e) => errs.push(e.message)));
    const p = await ctx.newPage();
    await p.goto(BASE + "index.html?who=kim&solo=ord"); await p.waitForFunction(() => typeof CONFIG !== "undefined" && !!CONFIG, null, { timeout: 30000 });
    // 체크한 수주: F5 두 줄(같은 품목) + F1 + F2, 다른 업체로 발주할 품목 하나
    await p.evaluate(() => {
      const L = (pos, fac, cd, name, qty) => ({ pos, key: "k" + pos, fac, cd, name, qty, so: fac + "T-" + pos, seq: "1" });
      const R = (cd, vendor) => ({ fac: "", cd, name: cd, vendor });
      ORD = { rows: [R("M1", "KET"), R("M2", "KET"), R("M9", "태양단자")], months: [], vends: ["KET"], vendNames: ["KET"], list: [], erp: [], edits: {}, flip: new Set(["k1", "k2", "k3", "k4", "k5"]),
        soo: [L(1, "F5", "M1", "AA1", 1000), L(2, "F5", "M1", "AA1", 2000), L(3, "F1", "M2", "AB1", 2000), L(4, "F2", "M2", "AB1", 2000), L(5, "F5", "M9", "TY1", 100), L(6, "F5", "M1", "AA1", 9000)] };
      $("ordOut").innerHTML = ordPickHtml();
    });
    const [k] = await Promise.all([ctx.waitForEvent("page"), p.evaluate(() => $("sooKet").click())]);
    await k.waitForSelector("#koPick b");
    must(/TY1 \(태양단자\)/.test(await k.textContent("#koPick")), "다른 업체 품목은 빼고 알려 줌");
    must(/차수.*납기일/.test(await k.textContent("#koNeed")) && !(await k.$("[data-dl]")), "차수 · 납기일을 넣기 전에는 발주서를 만들지 않음");
    const buf = (rows) => k.evaluate((r) => { const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(r), "Sheet1"); return XLSX.write(wb, { type: "base64", bookType: "biff8" }); }, rows);
    const f = async (name, rows) => ({ name, mimeType: "application/vnd.ms-excel", buffer: Buffer.from(await buf(rows), "base64") });
    await k.setInputFiles("#koPrev", [await f("대아홀딩스 12월 16일 5차 발주서 1공장.xls", table([["AA1", 3000], ["AB1", 4000]])), await f("대아홀딩스 12월 16일 5차 발주서 2공장.xls", table([["AA2", 500]], { dc: 222, po: "태국2(12/16~01/15)" }))]);
    await k.waitForFunction(() => KO.prev.length === 2);
    await k.setInputFiles("#koUnit", await f("품목.xls", [["No", "품목명△", "포장단위수량"], [1, "AA1", 1000], [2, "AB1", 3000]]));
    await k.waitForFunction(() => Object.keys(KO.units).length === 2);
    await k.fill("#koCha", "6"); await k.fill("#koRecv", "2026-12-16"); await k.fill("#koDue", "2027-01-15"); await k.dispatchEvent("#koDue", "change");
    const t = await k.$$eval("#koDocs .koDoc", (x) => x.map((e) => e.innerText));
    must(t.length === 2 && /중복: 5차 1공장/.test(t[0]) && /포장단위로 나누어떨어지지 않는 줄 1개/.test(t[1]), "1공장 중복, 2공장 최소 수량을 잡음");
    await k.fill('[data-q="2"][data-n="AB1"]', "6,000"); await k.dispatchEvent('[data-q="2"][data-n="AB1"]', "change");
    must(/문제를 찾지 못했습니다/.test((await k.$$eval("#koDocs .koDoc", (x) => x.map((e) => e.innerText)))[1]), "수량을 고치면 다시 검사");
    for (const [sel, ext] of [['[data-dl="2"]', "xls"], ['[data-dlx="2"]', "xlsx"]]) {
      const [d] = await Promise.all([k.waitForEvent("download"), k.click(sel)]), out = path.join(fs.mkdtempSync(path.join(os.tmpdir(), "ko-")), "o." + ext); await d.saveAs(out);
      must(d.suggestedFilename() === `대아홀딩스 12월 16일 6차 발주서 2공장.${ext}`, "파일 이름 " + d.suggestedFilename());
      const rows = await k.evaluate((b) => XLSX.utils.sheet_to_json(XLSX.read(b, { type: "base64" }).Sheets.Sheet1, { header: 1, defval: null }), fs.readFileSync(out).toString("base64"));
      must(JSON.stringify(rows[1].slice(0, 7)) === JSON.stringify([1, "AB1", 111, 222, 6000, "태국2(12/16~01/15)", 20270115]) && rows[0][8] === "※ 안내 1", `${ext}: F1·F2 합쳐 한 줄, 코드 · PO · 납품요청일 · 안내문`);
    }
    await k.setInputFiles("#koChk", await f("대아홀딩스 12월 16일 6차 발주서 1공장.xls", table([["AA2", 500], ["AA1", 3000, 78]])));
    await k.waitForSelector("#koChkOut .koRes.bad");
    must(/같은 줄 1개 \(합계 3,000\)/.test(await k.textContent("#koChkOut")), "직접 만든 발주서 검사: 5차에서 남은 줄");
    await k.reload(); await k.waitForSelector("#koPrevList [data-del]"); must(await k.evaluate(() => KO.prev.length) === 4, "만들거나 검사한 발주서도 이전 발주서로 남음");
    must(await k.evaluate(() => Object.keys(KO.units).length) === 2, "다시 열어도 이전 발주서 · 포장단위를 기억");
    must(!errs.length, "자바스크립트 오류 없음 " + errs.join(" / "));
  } finally { await browser.close(); srv.kill(); }
  console.log("KET 발주서 확인 끝");
})().catch((e) => { console.error("FAIL:", e.message); process.exit(1); });
