// 메일 첨부 → 주차 데이터 자동 넣기 (js/week-mail.js). 메일 작성기 프로그램은 흉내(지어낸 자료). 실행: node tests/week_mail_e2e.js
const { chromium } = require("playwright");
const { spawn } = require("child_process"), path = require("path");
const PORT = 9000 + Math.floor(Math.random() * 900), BASE = `http://127.0.0.1:${PORT}/`;
const ok = (c, m) => { if (!c) { console.error("FAIL:", m); process.exitCode = 1; } else console.log("ok:", m); };
const mail = (type, received, subject, names, vendor = "업체") => ({ id: type + received + vendor, type, received, subject, vendor, files: names.map((name) => ({ id: `${received.slice(0, 10)}/${type}/0000_${vendor}_${name}`, name })) });
(async () => {
  const srv = spawn("python3", ["-m", "http.server", String(PORT), "--bind", "127.0.0.1"], { cwd: path.resolve(__dirname, ".."), stdio: "ignore" });
  await new Promise((r) => setTimeout(r, 1000));
  let b;
  try {
    b = await chromium.launch();
    let on = true, calls = 0, broken = ""; const errs = [];
    const today = { generated: "2026-12-16 08:40", mails: [
      mail("ket_ship", "2026-12-16 08:00", "출하내역", ["출하.xlsx"], "KET"),
      mail("vendor_reply", "2026-12-16 08:10", "RE: 출하 요청", ["회신.xlsx", "사진.jpg", "안내.pdf"], "가나"),
      mail("vendor_reply", "2026-12-16 08:20", "RE: 출하 요청", ["회신.xlsx"], "다라"),
      mail("customs", "2026-12-16 08:30", "수출필증 송부", ["필증 F1DAE261212-ADT.pdf"]),
      mail("customs", "2026-12-16 08:31", "수입필증 송부", ["면장.pdf"], "관세"),
      mail("etc", "2026-12-16 08:32", "기타", ["기타.xlsx"]),
    ], recent: [mail("invoice", "2026-12-13 23:50", "Report Invoice", ["인보이스.xlsx"]), mail("th_request", "2026-12-14 00:10", "REQUEST SEA", ["Request_F1.xlsx"])] };
    const open = async () => {
      const c = await b.newContext(); await c.clock.install({ time: new Date("2026-12-16T09:00:00") });
      await c.route("**/weeklist/**", (r) => r.fulfill({ status: 404, body: "" }));
      await c.route("**/api/**", (r) => { calls++; const u = new URL(r.request().url());
        if (!on || u.port !== String(PORT)) return r.abort();
        if (u.pathname === "/api/ping") return r.fulfill({ json: { ok: true, app: "mailmaker" } });
        if (u.pathname === "/api/inbox/today") return r.fulfill({ json: { ok: true, today } });
        const id = u.searchParams.get("id"); return id === broken ? r.fulfill({ status: 404, json: {} }) : r.fulfill({ body: "내용 " + id }); });
      // 점검용 옛 크롬은 이 표시(loopback)를 몰라 요청을 거절한다. tool_links_e2e.js와 같이 점검에서만 뺀다
      await c.addInitScript(() => { const f = window.fetch.bind(window); window.fetch = (u, o) => { if (o && "targetAddressSpace" in o) { o = { ...o }; delete o.targetAddressSpace; } return f(u, o); }; });
      const p = await c.newPage(); p.on("pageerror", (e) => errs.push(e.message)); p.on("dialog", (d) => d.accept()); return p;
    };
    const done = async (p) => { await p.waitForFunction(() => document.getElementById("wmMsg").textContent && !document.getElementById("wmBtn").disabled); return p.innerText("#wmMsg"); };
    const names = (p, role) => p.locator(`.role[data-role="${role}"] li .nm`).allInnerTexts();
    const p = await open(); broken = today.mails[0].files[0].id;
    await p.goto(BASE + "week.html"); let m = await done(p);
    ok(/메일에서 5개 넣음 \(50주차 1개, 51주차 4개\) · 1개는 가져오지 못/.test(m), m);
    broken = ""; await p.click("#wmBtn"); m = await done(p);
    ok(/메일에서 1개 넣음/.test(m), "못 가져온 파일은 다음에 다시 넣음: " + m);
    ok((await names(p, "ketShip")).join() === "출하.xlsx", "KET 출하내역 칸");
    ok((await names(p, "reply")).sort().join() === "회신 (다라 1216).xlsx,회신.xlsx", "업체 회신: 엑셀만, 같은 이름은 덮지 않음 " + (await names(p, "reply")));
    ok((await names(p, "permit")).join() === "필증 F1DAE261212-ADT.pdf", "수출필증만");
    ok((await names(p, "request")).join() === "Request_F1.xlsx" && (await names(p, "invoice")).length === 0, "월요일 0시 메일은 이번 주, 일요일 메일은 지난주");
    ok(/📧 메일/.test(await p.innerText('.role[data-role="ketShip"] li')), "메일에서 온 파일 표시");
    if (process.argv[2]) await p.screenshot({ path: process.argv[2] });
    await p.click('.role[data-role="ketShip"] [data-del]'); await p.waitForTimeout(300);
    await p.reload(); m = await done(p);
    ok(/새로 넣을 메일 첨부가 없습니다/.test(m) && (await names(p, "ketShip")).length === 0 && (await names(p, "reply")).length === 2, "뺀 파일은 되살아나지 않고 겹쳐 넣지 않음");
    await p.click('[data-week="2026-W50"]'); await p.waitForTimeout(300);
    ok((await names(p, "invoice")).join() === "인보이스.xlsx", "지난주 인보이스는 50주차에");
    const old = await open(); delete today.recent; await old.goto(BASE + "week.html"); m = await done(old);
    ok(/메일에서 4개 넣음/.test(m), "새로 받지 않은 PC 프로그램에서도 오늘 것은 들어감: " + m);
    on = false; const q = await open(); await q.goto(BASE + "week.html"); m = await done(q);
    ok(/꺼져 있어/.test(m) && await q.locator("[data-add]").count() > 0, "프로그램이 꺼져 있으면 안내만");
    calls = 0; const k = await open(); await k.goto(BASE + "week.html?who=kim"); await k.waitForTimeout(700);
    ok(calls === 0 && !(await k.locator("#wmBar").isVisible()), "계장님 화면에서는 동작하지 않음");
    ok(!errs.length, "페이지 오류 없음 " + errs.join(" / "));
  } catch (e) { console.error("FAIL:", e.message); process.exitCode = 1; } finally { if (b) await b.close(); srv.kill(); }
})();
