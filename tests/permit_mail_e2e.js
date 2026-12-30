// 필증 요청 메일 초안 (js/week-permit-mail.js). 지어낸 자료, 메일 작성기 프로그램은 흉내. 실행: node tests/permit_mail_e2e.js [사진]
const { chromium } = require("playwright"), { spawn } = require("child_process"), path = require("path"), fs = require("fs");
const PORT = 9000 + Math.floor(Math.random() * 900), BASE = `http://127.0.0.1:${PORT}/`;
const ok = (c, m) => { if (!c) { console.error("FAIL:", m); process.exitCode = 1; } else console.log("ok:", m); };
(async () => {
  const srv = spawn("python3", ["-m", "http.server", String(PORT), "--bind", "127.0.0.1"], { cwd: path.resolve(__dirname, ".."), stdio: "ignore" });
  await new Promise((r) => setTimeout(r, 1000));
  let b; const errs = [], sent = [], calls = [];
  try {
    b = await chromium.launch(); const c = await b.newContext({ viewport: { width: 1200, height: 900 } });
    await c.route("**/weeklist/**", (r) => r.fulfill({ status: 404, body: "" }));
    await c.route("**/api/**", (r) => { const u = new URL(r.request().url()); if (u.port !== String(PORT)) return r.abort(); calls.push(u.pathname);
      if (u.pathname === "/api/ping") return r.fulfill({ json: { app: "mailmaker" } });
      if (u.pathname === "/api/outlook_drafts") { sent.push(...r.request().postDataJSON().mails); return r.fulfill({ json: { ok: true, results: [{ ok: true }] } }); }
      return r.fulfill({ json: { ok: true, today: null } }); });
    await c.addInitScript(() => { const f = window.fetch.bind(window); window.fetch = (u, o) => { if (o && "targetAddressSpace" in o) { o = { ...o }; delete o.targetAddressSpace; } return f(u, o); }; });   // 점검용 옛 크롬
    const p = await c.newPage(); p.on("pageerror", (e) => errs.push(e.message)); p.on("dialog", (d) => { errs.push(d.message()); d.accept(); });
    const add = (role, name) => p.evaluate(async ([role, name]) => { await wkPut(wkCur(), role, { name, bytes: new TextEncoder().encode("x") }, "t"); await whRender(); await whPermit(); }, [role, name]);
    await p.goto(BASE + "week.html"); await p.waitForFunction(() => typeof pmShow === "function");
    ok(!(await p.locator("#pmBox").isVisible()), "인보이스가 없으면 안 보임");
    await add("invoice", "F1DAE261212-ADT(D).xlsx"); await add("invoice", "F2DAE261212-SEA.xlsx"); await add("permit", "필증 F2DAE261212-SEA.pdf");
    await p.click("#pmTitle"); let t = await p.inputValue("#pmBody");
    ok(t.startsWith("안녕하세요") && t.includes("- F1DAE261212-ADT(D)") && !t.includes("F2DAE"), "필증 없는 번호만 적힘");
    if (process.argv[2]) await p.locator("section:has(#pmBox)").screenshot({ path: process.argv[2] });
    await p.click("#btnPmOutlook"); ok(!sent.length, "받는 사람이 비면 만들지 않음");
    await p.fill("#pmTo", "customs@"); await p.click("#btnPmOutlook"); ok(!sent.length, "주소 모양이 틀리면 만들지 않음");
    await p.fill("#pmTo", "customs@example.com"); await p.fill("#pmBody", t.replace("감사합니다.", "부탁드립니다. <b>"));
    await p.click("#btnPmOutlook"); await p.waitForFunction(() => !document.getElementById("btnPmOutlook").disabled && /임시 보관함/.test(document.getElementById("toast").textContent));
    ok(sent.length === 1 && sent[0].to.join() === "customs@example.com" && /F1DAE261212-ADT\(D\)/.test(sent[0].html) && /&lt;b&gt;/.test(sent[0].html), "Outlook 초안으로 넘김");
    const [dl] = await Promise.all([p.waitForEvent("download"), p.click("#btnPmEml")]); const eml = fs.readFileSync(await dl.path(), "utf8"), [h, bd] = eml.split("\r\n\r\n");
    ok(dl.suggestedFilename() === "수출신고필증 요청의 건.eml" && /^X-Unsent: 1/.test(h) && /To: customs@example\.com/.test(h) && Buffer.from(bd, "base64").toString().includes("F1DAE261212-ADT(D)"), "메일 파일 받기");
    await p.reload(); await p.waitForFunction(() => document.getElementById("pmBody").value); await add("invoice", "F5DAE261212-AIR.xlsx"); t = await p.inputValue("#pmBody");
    ok((await p.inputValue("#pmTo")) === "customs@example.com" && t.includes("부탁드립니다.") && t.includes("- F5DAE261212-AIR") && t.includes("- F1DAE"), "주소 · 문구는 기억하고 번호는 새로");
    await p.click("#pmTitle"); await p.fill("#pmBody", "고치는 중"); await p.evaluate(() => whRender()); await p.waitForTimeout(400); ok((await p.inputValue("#pmBody")) === "고치는 중", "고치던 글을 덮지 않음");
    await add("permit", "이름없음.png"); ok(/1개/.test(await p.textContent("#pmWarn")), "번호를 못 읽은 필증을 알림");
    await add("permit", "F1DAE261212-ADT.pdf"); await add("permit", "F5DAE261212-AIR.pdf"); ok(!(await p.locator("#pmBox").isVisible()), "필증이 다 오면 사라짐");
    await add("invoice", "F1DAE261213-ADT.xlsx"); await p.goto(BASE + "week.html?who=kim"); await p.waitForTimeout(600); ok(!(await p.locator("#pmBox").isVisible()), "계장님 화면에서는 안 보임");
    ok(!calls.some((x) => /send/i.test(x)) && !errs.length, "보내기 없음 · 오류 없음 " + errs.join(" / "));
  } catch (e) { console.error("FAIL:", e.message, errs.join(" / ")); process.exitCode = 1; } finally { if (b) await b.close(); srv.kill(); }
})();
