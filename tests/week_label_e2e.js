// 주차 이름(금요일 ETD 기준)과 에어·선박 겹침 칸 접기 확인.
// 실행: 저장소 루트에서  LC_ALL=C.UTF-8 node tests/week_label_e2e.js [화면 사진 폴더]
const { chromium } = require("playwright");
const { spawn, execFileSync } = require("child_process");
const path = require("path");
const ROOT = path.resolve(__dirname, ".."), SHOTS = process.argv[2];
const PORT = 8000 + Math.floor(Math.random() * 900), BASE = `http://127.0.0.1:${PORT}/`;
const must = (ok, msg) => { if (!ok) throw new Error(msg); console.log("  ✓ " + msg); };
const WEEKS = [["2026-11-23", "11,4"], ["2026-11-30", "12,1"], ["2026-12-14", "12,3"], ["2026-12-21", "12,4"], ["2026-12-28", "1,1"], ["2027-01-04", "1,2"], ["2027-01-25", "1,5"], ["2027-02-01", "2,1"]];

(async () => {
  const srv = spawn("python3", ["-m", "http.server", String(PORT), "--bind", "127.0.0.1"], { cwd: ROOT, stdio: "ignore" });
  for (let i = 0; i < 50; i++) { try { if ((await fetch(BASE)).ok) break; } catch (e) {} await new Promise((r) => setTimeout(r, 100)); }
  const browser = await chromium.launch(), errs = [];
  try {
    const ctx = await browser.newContext({ viewport: { width: 1200, height: 900 }, locale: "ko-KR", timezoneId: "Asia/Seoul" });
    await ctx.route("**/weeklist/**", (r) => r.fulfill({ status: 404, body: "" }));
    await ctx.route(/pretendard|fonts\./, (r) => r.fulfill({ body: "", contentType: "text/css" }));
    ctx.on("page", (p) => { p.on("pageerror", (e) => errs.push(e.message)); p.on("dialog", (d) => d.accept());   /* URGENT 아닌 에어도 모두 넣기 */ });
    const p = await ctx.newPage(); await p.goto(BASE + "index.html");
    await p.waitForFunction(() => typeof CONFIG !== "undefined" && !!CONFIG, null, { timeout: 30000 });
    const g = await ctx.newPage(); await g.goto(BASE + "gj/help.html");
    for (const [d, want] of WEEKS) {
      const a = await p.evaluate((x) => weekLabel(parseISO(x)).join(), d);
      const b = await g.evaluate((x) => { const [y, m, dd] = x.split("-").map(Number); return weekOf(new Date(y, m - 1, dd)).join(); }, d);
      must(a === want && b === want, `${d} 주 → ${want.replace(",", "월 ")}째주 (메일 작성기 · 업무 도우미)`);
    }
    const src = require("fs").readFileSync(path.join(ROOT, "make_drafts.py"), "utf8").match(/def week_label[\s\S]*?\n\n/)[0];
    const py = execFileSync("python3", ["-c", `import math, datetime as dt\n${src}\nprint(" ".join("%d,%d" % week_label(dt.date.fromisoformat(x)) for x in "${WEEKS.map((w) => w[0]).join(" ")}".split()))`]).toString().trim();
    must(py === WEEKS.map((w) => w[1]).join(" "), "Python 버전도 같은 주차");

    // 지어낸 리스트: 같은 품목이 에어와 첫 ETD(1/1) 선박에 함께 있음
    const buf = Buffer.from(await p.evaluate(() => {
      const wb = XLSX.utils.book_new(), add = (n, r) => XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(r), n);
      const cds = ["M020-900001", "M020-900002"];
      add("선박", [["Fac", "ITEM CD", "MAKER", "ITEM NM", "ETD 01-JAN-27", "ETD 08-JAN-27", "SUM", "BALANCE", "STOCK", "BALANCE 1", "B-R", "거래처명(매칭)"], ...cds.map((c, i) => ["F1", c, "AMP", "TEST-" + i, 1000, 500, 1500, 0, 0, 0, 0, "태양기전"])]);
      add("Air", [["FAC", "Item cd", "Maker", "Part Name", "Purchase request", "BALANCE", "STOCK", "BALANCE 1", "B-R", "Short Del.", "NEED ETD", "거래처명(매칭)"], ...cds.map((c, i) => ["F1", c, "AMP", "TEST-" + i, 300, 0, 0, 0, 0, "URGENT", "01-Jan-27", "태양기전"])]);
      return XLSX.write(wb, { type: "base64", bookType: "xlsx" });
    }), "base64");
    await p.evaluate(() => { $("mineOnly").checked = false; });
    await p.setInputFiles("#ship", { name: "시험 리스트.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: buf });
    await p.waitForSelector("#summary .dupWarn", { timeout: 8000 }).catch(async () => { throw new Error("겹침 칸이 안 나옴\n" + await p.evaluate(() => $("log").textContent + RESULT.mails.length)); });
    const subj = await p.evaluate(() => RESULT.mails.map((m) => m.subject));
    must(subj.length && subj.every((s) => /1월 1째주/.test(s)), "메일 제목이 1월 1째주: " + subj[0]);
    must(!(await p.isVisible(".dupTbl")) && /겹침 2품목 확인 필요/.test(await p.innerText(".dupWarn > summary")), "겹침 칸은 접혀 있고 건수만 보임");
    must(await p.evaluate(() => getComputedStyle(document.querySelector(".dupWarn")).backgroundColor) === "rgb(255, 255, 255)", "겹침 칸은 빨간색이 아님");
    if (SHOTS) await p.locator("#resultCard").screenshot({ path: path.join(SHOTS, "dup_closed.png") });
    await p.click(".dupWarn > summary"); must(await p.isVisible(".dupTbl"), "누르면 펼쳐짐");
    await p.waitForFunction(() => RESULT.dupOpen === true);
    if (SHOTS) await p.locator("#resultCard").screenshot({ path: path.join(SHOTS, "dup_open.png") });
    await p.locator(".dupchk").first().click();
    must(await p.isVisible(".dupTbl") && /1품목 확인 필요/.test(await p.innerText(".dupWarn > summary")), "체크해도 펼친 채로 남은 건수만 줄어듦");
    await p.click(".dupWarn > summary"); must(!(await p.isVisible(".dupTbl")), "다시 누르면 접힘");
    // 같은 메일을 이미 받았어도 메일 칸은 붉지 않고 글로만 알림
    await p.evaluate(() => { recordDownload(RESULT.mails); return runShip(false); });
    await p.waitForFunction(() => /이미/.test(($("mails").querySelector(".meta") || {}).textContent || ""), null, { timeout: 8000 });
    const card = await p.evaluate(() => { const m = document.querySelector("#mails .mail"); return { bg: getComputedStyle(m).backgroundColor, warn: m.querySelectorAll(".meta .warn").length, t: m.querySelector(".meta").textContent }; });
    must(card.bg === "rgba(0, 0, 0, 0)" && !card.warn && /겹침 2품목/.test(card.t) && !/🚨|⚠/.test(card.t), "이미 받은 메일 칸도 붉은색 · 주황색 없이 글로만 안내");
    if (SHOTS) await p.locator("#resultCard").screenshot({ path: path.join(SHOTS, "again.png") });
    must(!errs.length, "화면 오류 없음 " + errs.join(" / "));
  } finally { await browser.close(); srv.kill(); }
})().catch((e) => { console.error("✗ " + e.message); process.exit(1); });
