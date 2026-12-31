// 출고 점검 「엑셀로 받기」: 파일이 깨지지 않고, 급하지 않은 품목이 많으면 둘째 시트로 가는지. 지어낸 자료.
// 실행: node tests/chulgo_xlsx_e2e.js [저장할 폴더]
const { chromium } = require("playwright"), { spawn } = require("child_process"), path = require("path");
const PORT = 9000 + Math.floor(Math.random() * 900), DIR = process.argv[2];
const ok = (c, m) => { if (!c) { console.error("FAIL:", m); process.exitCode = 1; } else console.log("ok:", m); };
(async () => {
  const srv = spawn("python3", ["-m", "http.server", String(PORT), "--bind", "127.0.0.1"], { cwd: path.resolve(__dirname, ".."), stdio: "ignore" });
  await new Promise((r) => setTimeout(r, 1000));
  let b; const errs = [];
  try {
    b = await chromium.launch(); const p = await b.newPage(); p.on("pageerror", (e) => errs.push(e.message));
    await p.goto(`http://127.0.0.1:${PORT}/chulgo.html`); await p.waitForFunction(() => typeof downloadXlsx === "function" && !!window.JSZip);
    for (const n of [5, 400]) {   // n: 적게 출고 · 출고 안 됨 수
      const wait = p.waitForEvent("download", { timeout: 15000 });
      const more = await p.evaluate((n) => {
        CG.inb = []; CG.out = []; CG.inbFile = "입고.xls"; CG.outFile = "출고.xls"; CG.mode = { "2027-01-01": "sea" };
        const add = (i, inQ, outQ) => { const x = { key: "K" + i, cust: "M" + i, own: "S" + i, nm: "품목 " + i, unit: "PCS", vend: "가나" };
          for (const d of ["01", "08", "15"]) CG.inb.push({ ...x, day: "2026-12-" + d, qty: inQ, ord: "PO-" + i }); if (outQ) CG.out.push({ ...x, day: "2027-01-01", qty: outQ, plt: "1" }); };
        add("많음", 100, 500); add("같음", 100, 300); add("마지막", 100, 100); add("둘합", 100, 200); for (let i = 0; i < n; i++) add(i, 100, i % 2 ? 90 : 0);
        render(); downloadXlsx(); return CG.lastQty.c;
      }, n);
      const dl = await wait, file = DIR ? path.join(DIR, `chulgo_${n}.xlsx`) : await dl.path(); if (DIR) await dl.saveAs(file);
      const b64 = require("fs").readFileSync(file).toString("base64");
      const r = await p.evaluate(async (b64) => {
        const z = await JSZip.loadAsync(b64, { base64: true }), xml = []; for (const f of Object.keys(z.files).filter((f) => /worksheets\/sheet\d+\.xml$/.test(f)).sort()) xml.push(await z.file(f).async("string"));
        const order = ["sheetPr", "dimension", "sheetViews", "cols", "sheetData", "autoFilter", "mergeCells", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "ignoredErrors"];   // 엑셀이 정한 순서
        const wb = XLSX.read(b64, { type: "base64" });
        return { names: wb.SheetNames, rows: wb.SheetNames.map((s) => XLSX.utils.sheet_to_json(wb.Sheets[s], { header: 1, raw: false })),
          valid: xml.map((x) => { const d = new DOMParser().parseFromString(x, "text/xml"), t = [...d.documentElement.children].map((e) => e.tagName), k = t.map((n) => order.indexOf(n));
            return !d.querySelector("parsererror") && new Set(t).size === t.length && k.every((v, i) => v >= 0 && (!i || v > k[i - 1])) && !d.querySelector("sheetViews").attributes.length ? "" : t.join(); }) };
      }, b64);
      ok(r.valid.every((x) => !x), `${n}건: 엑셀 파일 규격에 맞음 ${r.valid.join(" / ")}`);
      const main = r.rows[0].flat().join("\n");
      ok(more.qMore === 1 && more.eq === 1 && more.eqLast === 1 && !main.includes("M마지막") && main.includes("M많음"), `${n}건: 많이 출고는 보고서에`);
      const box = await p.textContent("#cgResult"); ok(/수량 같음 2 \(마지막 입고분 기준 1 포함\)/.test(box) && /맞음으로 본 품목 1건/.test(box) && /M둘합/.test(box), `${n}건: 마지막 입고분 = 출고면 맞음, 다르면 그대로 표시`);
      if (n === 5) ok(r.names.length === 1 && main.includes("M4"), "적으면 예전처럼 한 시트에 모두");
      else {
        ok(r.names.length === 2 && r.rows[0].length < 60 && !main.includes("M399"), `많으면 보고서는 짧게 (${r.rows[0].length}줄)`);
        ok(r.rows[1].length === n + 2 && new Set(r.rows[1].slice(1).map((x) => x[2])).size === n + 1, `둘째 시트에 ${n}건이 빠짐없이 한 줄씩`);
        ok(r.rows[1][1].join().split("PO-").length === 4, "입고 내역도 그대로 있음");
      }
    }
    ok(!errs.length, "페이지 오류 없음 " + errs.join(" / "));
  } catch (e) { console.error("FAIL:", e.message, errs.join(" / ")); process.exitCode = 1; } finally { if (b) await b.close(); srv.kill(); }
})();
