// 주차 화면 수량 자동 대조 (js/week-check.js). 지어낸 자료. 실행: node tests/week_check_e2e.js [사진]
const { chromium } = require("playwright");
const { spawn } = require("child_process"), path = require("path");
const PORT = 9000 + Math.floor(Math.random() * 900), BASE = `http://127.0.0.1:${PORT}/`;
const ok = (c, m) => { if (!c) { console.error("FAIL:", m); process.exitCode = 1; } else console.log("ok:", m); };
const SH = ["판매처명", "납품번호", "자재번호", "PO번호", "출고일", "수량"], IH = ["품목명△", "입고일자", "입고수량", "거래처명", "거래처 품목코드", "발주번호"], KET = "한국단자공업(주)";
const ship = [SH, ["대아", "D1", "610455", "태국1", "2026.12.15", 1000], ["대아", "D1", "610456", "태국1", "2026.12.15", 500], ["대아", "D1", "610457", "태국1", "2026.12.15", 300], ["대아", "D2", "610458", "태국1", "2026.12.18", 700]];
const in1 = [IH, ["MG610455", "2026-12-16", 1000, KET, "610455", "P1"], ["MG610456", "2026-12-16", 400, KET, "610456", "P1"], ["AB-1", "2026-12-16", 50, "가나", "X1", "P2"], ["AB-2", "2026-12-16", 60, "가나", "X2", "P2"]];
const inv = [["INVOICE NO", "F1DAE261216-ADT"], [], ["No.", "Part Name", "Q'ty (PCS)", "Amount"], [1, "MG610455", 1000, 1], [2, "AB-1", 50, 1], [3, "AB-2", 70, 1], [4, "ZZ-9", 5, 1], ["TOTAL", "", 1125, 4]];
(async () => {
  const srv = spawn("python3", ["-m", "http.server", String(PORT), "--bind", "127.0.0.1"], { cwd: path.resolve(__dirname, ".."), stdio: "ignore" });
  await new Promise((r) => setTimeout(r, 1000));
  let b;
  try {
    b = await chromium.launch(); const errs = [], c = await b.newContext({ viewport: { width: 1300, height: 1000 } });
    await c.route("**/weeklist/**", (r) => r.fulfill({ status: 404, body: "" })); await c.route("**/api/**", (r) => r.abort());
    const p = await c.newPage(); p.on("pageerror", (e) => errs.push(e.message));
    // 넣을 파일을 통째로 바꾸고 결과 두 칸의 글자를 돌려준다. sheets: {이름: 줄들}
    const run = async (files) => { await p.evaluate(async (files) => {
      for (const r of await wkAll()) await wkDel(r.id);
      for (const [role, name, sheets] of files) { const wb = XLSX.utils.book_new(); for (const [sn, rows] of Object.entries(Array.isArray(sheets) ? { Sheet1: sheets } : sheets)) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), sn); await wkPut(wkCur(), role, { name, bytes: XLSX.write(wb, { type: "array", bookType: "xlsx" }) }, "t"); }
      await whRender();
    }, files); await p.waitForFunction(() => document.querySelectorAll("#wcOut .wc").length === 2); return p.$$eval("#wcOut .wc", (x) => x.map((e) => e.textContent)); };
    await p.goto(BASE + "week.html"); await p.waitForFunction(() => document.querySelectorAll("#wcOut .wc").length === 2);
    let [k, i] = await run([["ketShip", "s.xlsx", ship]]);
    ok(/전산 입고 파일을 기다리는 중/.test(k) && /인보이스 · 전산 입고 파일을 기다리는 중/.test(i), "파일이 모자라면 기다림");
    const base = [["ketShip", "s.xlsx", ship], ["inbound", "i1.xlsx", in1], ["invoice", "inv.xlsx", inv]];
    [k, i] = await run(base);
    ok(/입고 누락 1건 · 입고 적음 1건/.test(k) && /일치 1품목/.test(k), "KET: 누락 1 · 적음 1 · 일치 1"); ok(/뒤에 출하된 1줄/.test(k) && !/610458/.test(k), "입고 파일 뒤에 출하된 것은 누락이 아님");
    ok(/입고 없음 1건 · 입고 적음 1건/.test(i) && /일치 2품목/.test(i) && !/직접 확인/.test(i), "인보이스: 없음 1 · 적음 1 · 일치 2 (합계 줄 제외)");
    if (process.argv[2]) { await p.$$eval("#wcOut details", (x) => x.forEach((d) => (d.open = true))); await p.screenshot({ path: process.argv[2] }); }
    const r1 = [k, i].map((t) => t.match(/입고 [^ ]+ \d+건/g).join());
    [k, i] = await run([...base, ["inbound", "i2.xlsx", [...in1, ["AB-7", "2026-12-16", 9, "가나", "X7", "P2"]]]]);
    ok([k, i].map((t) => t.match(/입고 [^ ]+ \d+건/g).join()).join("|") === r1.join("|") && /겹친/.test(k), "누적 입고 파일이 두 개여도 두 번 세지 않음");
    [k, i] = await run([...base, ["invoice", "inv_rev.xlsx", inv]]); ok(/직접 확인 필요/.test(i) && /번호가 같은/.test(i), "같은 번호 인보이스 두 개는 직접 확인");
    [, i] = await run([base[0], base[1], ["invoice", "x.xlsx", [["메모"], ["글자"]]]]); ok(/직접 확인 필요/.test(i) && !/일치/.test(i), "모르는 인보이스 모양은 직접 확인");
    [, i] = await run([base[0], base[1], ["invoice", "x.xlsx", inv.map((r, n) => (n > 2 && n < 7 ? [r[0], "Q" + n, r[2], 1] : r))]]); ok(/직접 확인 필요/.test(i) && !/입고 없음 \d/.test(i), "품번이 안 맞는 인보이스는 직접 확인");
    [, i] = await run([base[0], base[1], ["invoice", "x.xlsx", { INVOICE: inv, PACKING: inv }]]); ok(/입고 없음 1건 · 입고 적음 1건/.test(i), "패킹리스트 장을 두 번 세지 않음");
    [k] = await run([base[0], ["inbound", "n.xlsx", in1.filter((r) => r[3] !== KET)]]); ok(/직접 확인 필요/.test(k), "KET 줄이 없는 입고 파일은 직접 확인");
    [k, i] = await run([["ketShip", "s.xlsx", ship.slice(0, 2)], base[1].slice(0, 2).concat([in1.slice(0, 2)]), ["invoice", "inv.xlsx", inv.slice(0, 4)]]); ok(/모두 일치 \(1품목\)/.test(k) && /모두 일치 \(1품목\)/.test(i), "다 맞으면 모두 일치");
    // 원래 화면과 같은 결과
    await p.goto(BASE + "ket-check.html"); const same = await p.evaluate(([s, i]) => { const T = (rows) => [{ file: "x", rows, ...readTable(rows) }]; RPA.rpaIn = T(s); RPA.inb = T(i); return cmpData().rows.map((r) => r.key + r.st).join(); }, [ship, in1]);
    ok(same === "610457입고 누락,610458입고 누락,610456입고 적음,610455일치", "KET 대조 화면 계산은 그대로");
    await p.goto(BASE + "week.html?who=kim"); await p.waitForTimeout(600); ok(!(await p.locator("#wcSec").isVisible()), "계장님 화면에서는 안 보임");
    ok(!errs.length, "페이지 오류 없음 " + errs.join(" / "));
  } catch (e) { console.error("FAIL:", e.message); process.exitCode = 1; } finally { if (b) await b.close(); srv.kill(); }
})();
