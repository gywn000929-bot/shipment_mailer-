// 홈(gj/index.html) 「오늘 할 카드 · 이번 주 리스트 한 번만 넣기 · 넣을 파일 안내 · 이번 주 진행」 확인.
// 실행: 저장소 루트에서  LC_ALL=C.UTF-8 node tests/gj_home_e2e.js [스크린샷 폴더]
// 확인하는 것
//  1) 월요일·수요일에 그 요일 카드가 맨 위(「오늘」 표시)
//  2) 홈에 리스트가 아닌 엑셀을 넣으면 쉬운 말 안내, 보관하지 않음 / 리스트를 넣으면 보관
//  3) 📅 월요일 메일 카드 → 보관한 리스트가 자동으로 들어가 만든 메일이, 같은 파일을 직접 넣어 만든 메일과 똑같다
//  4) 발주 점검 ①·연호 ②·업체별 품목·리스트 비교 「전」 칸에 보관한 리스트가 들어간다
//  5) 메일 작성기 선박리스트 칸에 리스트가 아닌 엑셀을 넣으면 칸 안에 안내가 나온다
//  6) 이번 주 진행 표에 카드마다 줄이 있다
//  7) 계장님 할 일 화면·모든 도구 목록에 남효주만 하는 일(수요일 에어 메일·KET 대기건·연호)이 없다
const { chromium } = require("playwright");
const { spawn } = require("child_process");
const path = require("path");
const ROOT = path.resolve(__dirname, "..");
const PORT = 8000 + Math.floor(Math.random() * 900), BASE = `http://127.0.0.1:${PORT}/`;
const SHOT = process.argv[2] || "";
const LIST = path.join(ROOT, "sample/ship_sample.xlsx"), NOT_LIST = path.join(ROOT, "config_kim.xlsx");
const MON = new Date("2026-12-14T10:00:00+09:00"), WED = new Date("2026-12-16T10:00:00+09:00");
const errs = [];
const must = (ok, msg) => { if (!ok) throw new Error(msg); console.log("  ✓ " + msg); };

async function ctxAt(browser, when) {
  const ctx = await browser.newContext({ viewport: { width: 1400, height: 1000 }, locale: "ko-KR", timezoneId: "Asia/Seoul" });
  await ctx.route("**/weeklist/**", (r) => r.fulfill({ status: 404, body: "" }));   // 저장소에 실제로 올린 이번 주 리스트는 이 점검에 쓰지 않음
  await ctx.clock.install({ time: when });
  await ctx.route(/pretendard|fonts\./, (r) => r.fulfill({ body: "", contentType: "text/css" }));
  if (process.env.XLSX_LOCAL) await ctx.route("**/xlsx.bundle.js", (r) => r.fulfill({ path: process.env.XLSX_LOCAL, contentType: "text/javascript" }));
  ctx.on("page", (p) => p.on("pageerror", (e) => errs.push(p.url().split("/").pop() + ": " + e.message)));
  return ctx;
}
const mailsOf = (page) => page.evaluate(() => (RESULT.mails || []).map((m) => ({ v: m.vendor, s: m.subject, to: m.to, cc: m.cc, b: m.body, a: (m.attachments || []).map((x) => x.name || x.filename || String(x)) })));
async function waitMails(page) { await page.waitForFunction(() => typeof RESULT !== "undefined" && RESULT.mails && RESULT.mails.length > 0, null, { timeout: 30000 }); await page.waitForTimeout(500); }

(async () => {
  const srv = spawn("python3", ["-m", "http.server", String(PORT), "--bind", "127.0.0.1"], { cwd: ROOT, stdio: "ignore" });
  for (let i = 0; i < 50; i++) { try { if ((await fetch(BASE)).ok) break; } catch (e) {} await new Promise((r) => setTimeout(r, 100)); }
  const browser = await chromium.launch();
  try {
    // ── 기준: 리스트를 메일 작성기에 직접 넣어 만든 메일 (보관된 리스트 없음)
    console.log("기준 메일 (직접 넣기)");
    const c0 = await ctxAt(browser, MON), p0 = await c0.newPage();
    await p0.goto(BASE + "index.html?who=kim&mode=mon");
    await p0.waitForFunction(() => typeof CONFIG !== "undefined" && !!CONFIG, null, { timeout: 30000 });
    must(await p0.$$eval("#dropShip .wfUse", (x) => x.length) === 0, "보관한 리스트가 없으면 다시 넣기 버튼이 없음");
    await p0.setInputFiles("#ship", LIST); await waitMails(p0);
    const base = await mailsOf(p0);
    must(base.length > 0, `직접 넣어 만든 메일 ${base.length}통`);
    await c0.close();

    // ── 월요일 홈
    console.log("월요일 홈");
    const c = await ctxAt(browser, MON), h = await c.newPage();
    await h.goto(BASE + "gj/index.html?who=kim");
    const firstToday = await h.$$eval("#cardsToday .flow", (x) => x.map((t) => t.id));
    must(firstToday[0] === "f_mon" && !!(await h.$("#f_mon #c_pal")) && !!(await h.$("#f_mon #c_diff")), "월요일: 오늘 버튼 맨 위 = " + firstToday.join(",") + ", 리스트 비교·파렛트는 월요일 메일 아래 「이어서」");
    must(await h.$$eval("#cardsToday .flow .tag", (x) => x.length) === firstToday.length, "오늘 버튼에 「오늘」 표시");
    must((await h.textContent("#c_mon .need")).includes("선박 및 에어리스트"), "버튼마다 넣을 파일 한 줄");
    must((await h.$$eval(".flow", (x) => x.length)) === 5, "계장님 홈: 하는 일 버튼 5개");
    for (const id of ["#progCard", "#toolsCard", "#pagesCard", "#wkCard"]) must(!(await h.isVisible(id)), "계장님 홈: " + id + " 접힘");
    must(await h.isVisible("#moreCard") && !(await h.isVisible("#moreTools")), "계장님 홈: 더 보기는 눌러야 펼쳐짐");
    must((await h.$$eval(".gjnav a, nav a", (x) => x.length)) <= 6, "계장님 홈: 위쪽 메뉴 5개 안팎");
    must(!!(await h.$("#tdList input[data-k='1-0']")), "계장님 홈: 오늘 할 일 체크 칸");
    await h.setInputFiles("#wFile", NOT_LIST);
    await h.waitForFunction(() => /아닌 것 같아요/.test(document.getElementById("wDrop").textContent));
    must(!(await h.evaluate(() => WeekFile.info())), "리스트가 아닌 엑셀은 보관하지 않고 쉬운 말로 안내");
    await h.setInputFiles("#wFile", LIST);
    await h.waitForFunction(() => /ship_sample\.xlsx/.test(document.getElementById("wDrop").textContent) && !!WeekFile.info());
    must((await h.textContent("#wDrop")).includes("선박"), "리스트 보관: " + (await h.textContent("#wDrop")).trim().slice(0, 60));
    must((await h.getAttribute("#c_mon", "href")).includes("wf=1"), "월요일 메일 카드 주소에 자동 넣기 표시");
    if (SHOT) await h.screenshot({ path: SHOT + "/home_mon.png", fullPage: true });

    // 📅 월요일 메일 카드 → 자동으로 리스트가 들어가 메일이 만들어짐 → 직접 넣은 것과 같음
    console.log("월요일 메일 (보관한 리스트로)");
    await h.click("#c_mon");
    await h.waitForURL(/index\.html/);
    await waitMails(h);
    must((await h.textContent("#shipName")).includes("ship_sample.xlsx"), "선박리스트 칸에 보관한 리스트가 들어감");
    const again = await mailsOf(h);
    must(JSON.stringify(again) === JSON.stringify(base), `만든 메일 ${again.length}통이 직접 넣은 것과 받는 사람·제목·본문·첨부까지 같음`);
    if (SHOT) await h.screenshot({ path: SHOT + "/mailer_wf.png" });

    // 다른 화면의 리스트 칸
    console.log("다른 화면");
    const b = await c.newPage(); await b.goto(BASE + "balju.html?wf=1"); await b.waitForURL(/solo=ord/);
    await b.waitForFunction(() => /ship_sample/.test(document.getElementById("ordListName").textContent), null, { timeout: 20000 });
    must(true, "발주 점검 ① 칸에 들어감 (보관 리스트로 열기)");
    const y = await c.newPage(); await y.goto(BASE + "yeonho.html?wf=1");
    await y.waitForFunction(() => /ship_sample/.test(document.querySelector('.drop[data-k="list"] .st').textContent), null, { timeout: 20000 });
    must(true, "연호 ② 칸에 들어감");
    const l = await c.newPage(); await l.goto(BASE + "gj/look.html");
    await l.waitForSelector("#drop .wfUse"); await l.click("#drop .wfUse");
    await l.waitForFunction(() => /ship_sample\.xlsx · 선박/.test(document.getElementById("fname").textContent));
    must(true, "업체별 품목: 다시 넣기 버튼으로 들어감, 파일 고르는 창은 안 열림");
    const df = await c.newPage(); await df.goto(BASE + "gj/diff.html?wf=1");
    await df.waitForFunction(() => /ship_sample/.test(document.getElementById("nA").textContent) && document.getElementById("nB").textContent === "아직 없음");
    must(true, "리스트 비교: 「전」 칸에만 들어감");

    // 메일 작성기에 리스트 아닌 엑셀
    const w = await c.newPage(); await w.goto(BASE + "index.html?who=kim&mode=mon");
    await w.waitForSelector("#dropShip .wfUse");
    await w.setInputFiles("#ship", NOT_LIST);
    await w.waitForSelector("#dropShip .wfWarn");
    must((await w.textContent("#dropShip .wfWarn")).includes("아닌 것 같아요"), "메일 작성기: 리스트 아닌 엑셀이면 칸 안에 안내");
    must((await w.evaluate(() => WeekFile.info().name)) === "ship_sample.xlsx", "잘못 넣은 파일로 보관 리스트가 바뀌지 않음");

    // 이번 주 진행
    await h.goto(BASE + "gj/index.html?who=kim");
    must(/리스트만 넣음/.test(await h.textContent("#f_ord .st")), "발주 점검 버튼에 리스트만 넣음 표시");
    const flowTx = await h.$$eval(".flow", (x) => x.map((r) => r.textContent).join(" "));
    must(!/연호|KET 대기건|수요일 금요일 에어/.test(flowTx), "계장님 홈: 남효주만 하는 일(수요일 에어 메일·KET 대기건·연호) 없음");
    must(!(await h.$$eval("#cardsToday a, #cardsRest a", (x) => x.map((t) => t.id))).some((id) => ["c_wed", "c_ket", "c_yh"].includes(id)), "계장님 홈: 남효주만 하는 버튼 없음");
    const toolsK = await h.$$eval("#moreTools a", (x) => x.map((a) => a.getAttribute("href") + " " + a.textContent));
    must(toolsK.length > 10 && !toolsK.some((t) => /(^|\/)(yeonho|ket|list|gyejang|stock)\.html|수요일 REMAIN/.test(t)), "계장님 더 보기: 연호·KET 대기건·수요일 REMAIN·리스트 만들기·리스트 공유 메일·재고 리스트 없음");
    await h.goto(BASE + "gj/index.html?who=nam");
    must(/했음/.test(await h.textContent("#f_yh .st")), "남효주 홈: 연호 버튼에 했음 표시");
    const flowsN = await h.$$eval(".flow", (x) => x.map((f) => f.id));
    must(flowsN.length === 10 && ["f_list", "f_wed", "f_ket", "f_yh", "f_inb"].every((k) => flowsN.includes(k)), "남효주 홈: 하는 일 버튼 10개(리스트 만들기·수요일 에어 메일·KET 대기건·연호·입고 파일 포함) = " + flowsN.join(","));
    const hrefN = await h.$$eval(".flow a", (x) => x.map((a) => a.getAttribute("href")));
    must(["list.html", "gyejang.html", "yeonho.html", "stock.html", "ket.html", "inbound.html", "check.html", "match.html"].every((f) => hrefN.some((t) => t.includes(f))), "남효주 홈: 이어지는 화면이 버튼 아래에 있음");
    for (const id of ["#progCard", "#toolsCard", "#pagesCard", "#wkCard"]) must(!(await h.isVisible(id)), "남효주 홈: " + id + " 접힘");
    must((await h.isVisible("#moreCard")) && !(await h.isVisible("#moreTools")), "남효주 홈: 더 보기는 접힌 채");
    const navN = await h.$$eval("nav a", (x) => x.map((a) => a.getAttribute("href")));
    must(navN.length <= 7 && navN.includes("dash.html"), "남효주 위쪽 메뉴: 줄이고 내 대시보드 포함 = " + navN.join(","));
    must((await h.$$eval("a", (x) => x.filter((a) => /홈/.test(a.textContent)).length)) === 1 && !/홈/.test(await h.textContent(".top")), "남효주 홈: 「홈」은 위쪽 메뉴에 한 번만");
    must((await h.textContent("#sumTodo b")) === "0/7" && (await h.textContent("#sumList b")) === "넣음" && (await h.textContent("#sumWait b")) === "기록 없음", "남효주 홈: 요약 3칸 (할 일 · 회신 대기 · 리스트)");
    must(!!(await h.$("#todayCard #cardsToday #f_mon")) && !!(await h.$("#todayCard #tdList")), "남효주 홈: 체크와 오늘 버튼이 한 칸에");
    await h.check("#tdList input[data-k='1-0']");
    must((await h.textContent("#sumTodo b")) === "1/7" && (await h.$eval(".bar i", (e) => e.style.width)) === "14%", "남효주 홈: 체크하면 요약·진행률이 바로 바뀜");
    must(/공개 저장소/.test(await h.textContent("#wHint")), "남효주 홈: 올리기를 누르면 공개된다는 안내");
    const lowPill = await h.$$eval(".tile .pill", (x) => { const L = (c) => { const v = c.match(/[\d.]+/g).slice(0, 3).map((n) => { n /= 255; return n <= 0.03928 ? n / 12.92 : ((n + 0.055) / 1.055) ** 2.4; }); return 0.2126 * v[0] + 0.7152 * v[1] + 0.0722 * v[2]; };
      return x.filter((e) => { const s = getComputedStyle(e), a = L(s.color), b = L(s.backgroundColor); return (Math.max(a, b) + 0.05) / (Math.min(a, b) + 0.05) < 4.5; }).map((e) => e.closest(".tile").id); });
    must(!lowPill.length, "남효주 홈: 모든 카드의 했음·아직 글씨가 잘 보임 " + lowPill.join(","));
    // 계장님 이번 주 할 일 화면들
    for (const u of ["gj/today.html", "gj/away.html", "gj/print.html", "kim.html", "kim-print.html"]) {
      await h.goto(BASE + u); await h.waitForTimeout(300);
      const tx = await h.evaluate(() => document.body.innerText), hr = await h.$$eval("a", (x) => x.map((a) => a.getAttribute("href") || ""));
      must(!/REMAIN|대기건|파렛트 번호|금요일 에어 메일|연호 발주/.test(tx) && !hr.some((x) => /mode=wed|ket\.html|yeonho\.html/.test(x)), u + ": 수요일 에어 메일·KET 대기건·연호 없음");
    }
    if (SHOT) await h.screenshot({ path: SHOT + "/home_after.png", fullPage: true });
    await c.close();

    // ── 수요일·다음 주
    console.log("수요일 · 다음 주");
    const c2 = await ctxAt(browser, WED), h2 = await c2.newPage();
    await h2.goto(BASE + "gj/index.html?who=kim");
    const t2 = await h2.$$eval(".flow", (x) => x.map((t) => t.id));
    must(!t2.includes("f_wed") && !t2.includes("f_ket") && t2.length === 5 && (await h2.$$eval("#cardsToday .tag", (x) => x.length)) === 0, "수요일 계장님 홈: 버튼 5개, 「오늘」 표시 없음 = " + t2.join(","));
    must(!/쉬는 날/.test(await h2.textContent("#cardsH")), "수요일 계장님 홈: 쉬는 날 안내가 나오지 않음");
    must((await h2.$$("#todayCard .flow")).length === 0 && (await h2.textContent("#sumTodo b")) === "0/2", "수요일 계장님 홈: 오늘 버튼 없음, 요약 0/2");
    await h2.goto(BASE + "gj/index.html?who=nam");
    const t3 = await h2.$$eval("#cardsToday .flow", (x) => x.map((t) => t.id));
    must(t3[0] === "f_wed" && t3.includes("f_ket") && !t3.includes("f_mon"), "수요일 남효주 홈: 오늘 버튼 = " + t3.join(","));
    await c2.close();

    // ── 화요일 계장님 홈: 요약·바로가기·글씨, 처음 쓰는 PC에서 계장님 화면 기억
    console.log("계장님 홈 · 기억하기");
    const c3 = await ctxAt(browser, new Date(MON.getTime() + 864e5)), k = await c3.newPage();
    const who = () => k.$$eval("nav a", (x) => x.some((a) => a.getAttribute("href") === "kdash.html") ? "kim" : "nam"), cfg = () => k.evaluate(() => localStorage.getItem("mailmaker_cfg"));
    await k.goto(BASE + "gj/index.html?who=kim");
    must((await k.textContent("#sumTodo b")) === "0/3" && !!(await k.$("#todayCard #f_rep")) && (await k.$$(".flow")).length === 5, "화요일 계장님 홈: 요약 0/3, 회신 확인 버튼이 할 일 바로 아래, 버튼 5개");
    must((await k.$$eval("#tdList li a", (x) => x.map((a) => a.getAttribute("href")).join())) === "replies.html,../invoice.html?who=kim", "화요일 계장님 홈: 회신 확인 · 인보이스에 열기 링크");
    await k.check("#tdList input[data-k='2-0']");
    must((await k.textContent("#sumTodo b")) === "1/3" && /1\/3/.test(await k.textContent("#tdCnt")) && (await k.isChecked("#tdList input[data-k='2-0']")), "계장님 홈: 체크하면 요약이 바로 바뀜");
    must(/파일 필요 없음/.test(await k.textContent("#c_rep .need")), "계장님 홈: 파일 필요 없음 문구");
    must((await k.$$eval(".tile.dark .pill", (x) => x.every((e) => getComputedStyle(e).color === "rgb(31, 68, 112)"))), "계장님 홈: 파란 카드의 아직 글씨가 보임");
    await k.goto(BASE + "gj/replies.html"); must((await who()) === "kim", "계장님 주소로 한 번 들어오면 다른 화면도 계장님 메뉴");
    await k.goto(BASE + "index.html"); await k.waitForFunction(() => typeof CONFIG !== "undefined" && !!CONFIG);
    must((await cfg()) === "config_kim.xlsx", "처음 쓰는 PC: 메일 작성기도 계장님 설정으로 열림");
    await k.goto(BASE + "gj/index.html"); must((await who()) === "kim", "메일 작성기를 거쳐 홈으로 와도 계장님 홈");
    await k.evaluate(() => localStorage.setItem("mailmaker_cfg", "config.xlsx"));
    await k.goto(BASE + "gj/index.html"); must((await who()) === "nam", "메일 작성기에서 설정을 바꾸면 그쪽을 따름");
    await k.goto(BASE + "gj/index.html?who=kim"); must((await cfg()) === "config.xlsx", "남효주 PC에서 계장님 홈을 봐도 메일 작성기 설정은 그대로");
    await k.goto(BASE + "gj/index.html?who=nam"); await k.goto(BASE + "gj/replies.html"); must((await who()) === "nam", "남효주 주소로 다시 들어오면 남효주 화면");
    await c3.close();
  } finally { await browser.close(); srv.kill(); }
  if (errs.length) throw new Error("페이지 오류: " + errs.join(" / "));
  console.log("OK");
})().catch((e) => { console.error("FAIL:", e.message || e); process.exit(1); });
