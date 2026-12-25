// 주차 데이터(js/week.js · week.html): 한 번 넣은 파일을 다른 화면에서 다시 쓰기, 「이번 주 리스트」와 맞추기, 필증 대조, 묶음 옮기기
// 실행: node tests/week_cycle_e2e.js (서버는 스스로 띄움)
const { chromium } = require("playwright");
const { spawn } = require("child_process"), path = require("path"), fs = require("fs"), os = require("os");
const ROOT = path.resolve(__dirname, ".."), PORT = 9000 + Math.floor(Math.random() * 900), BASE = `http://127.0.0.1:${PORT}/`;
const ok = (c, m) => { if (!c) { console.error("FAIL:", m); process.exitCode = 1; } else console.log("ok:", m); };
const LIST = path.join(__dirname, "fixtures", "etd_now.xlsx");
(async () => {
  const srv = spawn("python3", ["-m", "http.server", String(PORT), "--bind", "127.0.0.1"], { cwd: ROOT, stdio: "ignore" });
  await new Promise((r) => setTimeout(r, 1200));
  let b;
  try {
    b = await chromium.launch();
    const errs = [], open = async () => { const c = await b.newContext({ acceptDownloads: true }); await c.route("**/weeklist/**", (r) => r.fulfill({ status: 404, body: "" })); c.on("page", (p) => p.on("pageerror", (e) => errs.push(e.message))); return c; };
    const c = await open(), p = await c.newPage(), go = async (u) => { await p.goto(BASE + u, { waitUntil: "load" }); await p.waitForTimeout(700); };
    const chip = (inp) => p.locator(`.wk-chip[data-inp="${inp}"] button`);
    const file = (name, rows) => p.evaluate(([rows]) => { const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), "Sheet1"); return XLSX.write(wb, { type: "base64", bookType: "xlsx" }); }, [rows]).then((s) => ({ name, mimeType: "", buffer: Buffer.from(s, "base64") }));

    await go("invoice.html");
    ok(await chip("rcvFile").count() === 0 || !(await chip("rcvFile").first().isVisible()), "처음에는 단추 없음");
    await p.setInputFiles("#rcvFile", await file("금주 입고.xlsx", [["품목명△", "입고수량"], ["A", 10]])); await p.waitForTimeout(500);
    await go("ket-check.html");
    ok(/금주 입고\.xlsx/.test(await chip("cmpInFiles").innerText()), "인보이스 대조에 넣은 입고 파일이 KET 대조 칸에 나옴");
    await chip("cmpInFiles").click();
    ok(await p.evaluate(() => document.getElementById("cmpInFiles").files.length === 1 || /금주 입고/.test(document.body.innerText)), "단추를 누르면 그 칸에 들어감");

    // 메일 작성기: 리스트 칸 단추는 「↺ 이번 주 리스트」 하나만, 계장님 화면에는 📂 단추 없음
    await go("index.html?me=1"); await p.setInputFiles("#ship", LIST); await p.waitForFunction(() => WeekFile.info()); await p.waitForTimeout(700); await go("index.html?me=1");
    { const n = [await p.locator("#dropShip .wfUse").count(), await chip("ship").count()]; ok(n[0] === 1 && n[1] === 0, `리스트 단추가 두 개 나오지 않음 (${n})`); }
    await go("chulgo.html"); ok(/etd_now/.test(await chip("cgAir").innerText()), "출고 점검에는 📂 리스트 단추");
    await go("week.html"); ok(await p.locator('.role[data-role="list"] li').count() === 1, "주차 화면 리스트 칸 1개(겹치지 않음)");

    // 필증 대조
    const add = async (role, f) => { const [fc] = await Promise.all([p.waitForEvent("filechooser"), p.click(`[data-add="${role}"]`)]); await fc.setFiles(f); await p.waitForTimeout(500); };
    await add("invoice", [await file("inv1.xlsx", [["INVOICE NO", "F1DAE261212-ADT(D)"]]), await file("inv2.xlsx", [["INVOICE NO", "F2DAE261212-SEA"]])]);
    await add("permit", [{ name: "필증 F1DAE261212-ADT.pdf", mimeType: "application/pdf", buffer: Buffer.from("x") }]);
    ok(/필증이 아직 없는 인보이스 1건/.test(await p.innerText("#whPermit")) && /F2DAE261212-SEA/.test(await p.innerText("#whPermit tr.bad")), "필증 없는 인보이스 1건 표시");

    // 묶음 받기 → 새 PC에서 불러오기
    const [d] = await Promise.all([p.waitForEvent("download"), p.click("#btnWhExport")]);
    const f = path.join(os.tmpdir(), `wk_${PORT}.json`); await d.saveAs(f);
    const c2 = await open(), q = await c2.newPage(); await q.goto(BASE + "week.html"); await q.setInputFiles("#whImp", f); await q.waitForTimeout(800); fs.unlinkSync(f);
    ok(await q.locator(".role li").count() === await p.locator(".role li").count(), "묶음을 새 PC에서 불러오면 파일 수가 같음");

    // 홈에 넣은 이번 주 리스트 → 주차 화면, 거꾸로 주차 화면에 넣은 리스트 → 메일 작성기
    const c3 = await open(), h = await c3.newPage(); await h.goto(BASE + "gj/index.html?who=nam"); await h.setInputFiles("#wFile", LIST); await h.waitForFunction(() => WeekFile.info());
    ok(await h.locator('#moreTools a[href*="week.html"]').count() === 1, "남효주 홈 더 보기에 링크");
    await h.goto(BASE + "week.html"); await h.waitForTimeout(1000);
    ok(await h.locator('.role[data-role="list"] li').count() === 1, "홈에 넣은 이번 주 리스트가 주차 화면에도 나옴");
    h.on("dialog", (x) => x.accept()); await h.click('.role[data-role="list"] [data-del]'); await h.waitForTimeout(400); await h.reload(); await h.waitForTimeout(800);
    ok(await h.locator('.role[data-role="list"] li').count() === 0, "뺀 리스트가 다시 생기지 않음");
    const c4 = await open(), w = await c4.newPage(); await w.goto(BASE + "week.html"); await w.waitForTimeout(500);
    const [fc] = await Promise.all([w.waitForEvent("filechooser"), w.click('[data-add="list"]')]); await fc.setFiles(LIST); await w.waitForFunction(() => WeekFile.info());
    await w.goto(BASE + "index.html?me=0"); await w.waitForTimeout(1200);
    ok(await w.locator("#dropShip .wfUse").count() === 1, "주차 화면에 넣은 리스트를 메일 작성기에서 다시 씀");
    ok(await w.locator(".wk-chip:visible").count() === 0 && await w.locator("#wkBar").count() === 0, "계장님 화면에는 📂 단추·주차 띠 없음");
    await w.goto(BASE + "index.html?me=0"); await w.setInputFiles("#remainFile", LIST); await w.waitForTimeout(500);
    for (const u of ["index.html?who=kim&me=1", "invoice.html?who=kim", "inbound.html?who=kim", "chulgo.html?who=kim", "list.html?who=kim"]) { await w.goto(BASE + u); await w.waitForTimeout(500);
      ok(await w.locator(".wk-chip:visible").count() === 0 && await w.locator("#wkBar").count() === 0, `${u}: 그대로`); }
    await w.goto(BASE + "gj/index.html?who=kim"); await w.waitForTimeout(500);
    ok(await w.locator('a[href*="week.html"]').count() === 0, "계장님 홈에는 링크 없음");
    ok(!errs.length, "페이지 오류 없음 " + errs.slice(0, 3).join(" / "));
  } catch (e) { console.error("FAIL:", e.message); process.exitCode = 1; } finally { if (b) await b.close(); srv.kill(); }
})();
