/* 차월 선박 요청 현황 보고 (monthly.html)
   shiplog.js가 쌓은 기록으로 부장님 보고 표를 만든다.
   표: FAC | 직전 2개월 요청수량·품목수 | 차월 ETD 요청수량 주차별 접수 현황(기록한 날마다 요청수량·품목수) | REMARK(포함된 ETD 날짜)
   본문: "부장님 수고 많으십니다. → 하기 [기준일] 기준 공장별 [차월] 선박 요청 현황입니다. → 감사합니다." */
"use strict";
const MR_FACS = ["F1", "F2", "F5"];
const mrYm = (y, m) => `${y}-${String(m).padStart(2, "0")}`;
const mrShift = (ym, n) => { const [y, m] = ym.split("-").map(Number); const d = new Date(y, m - 1 + n, 1); return mrYm(d.getFullYear(), d.getMonth() + 1); };
const mrLabel = (ym) => `${+ym.split("-")[1]}월`;
const mrNum = (n) => (n ? n.toLocaleString("en-US") : "-");

function mrModel() {
  const log = store.get(SHIPLOG_LS, []), T = $("mrMonth").value, P = [mrShift(T, -2), mrShift(T, -1)];
  const latest = (ym) => { for (let i = log.length - 1; i >= 0; i--) if (log[i].month && log[i].month[ym]) return log[i]; return null; };
  const prev = P.map((ym) => { const e = latest(ym); return { ym, e, v: (f) => (e && e.month[ym][f]) || { qty: 0, items: 0 } }; });
  const snaps = log.filter((e) => e.month && e.month[T]);
  const v = (e, f) => (e.month[T][f]) || { qty: 0, items: 0 };
  const etdDays = [...new Set(snaps.flatMap((e) => e.etd.filter((x) => x.ym === T).map((x) => x.day)))];
  const lastDays = snaps.length ? snaps[snaps.length - 1].etd.filter((x) => x.ym === T).map((x) => x.day) : [];
  return { T, prev, snaps, v, etdDays, lastDays, log };
}
function mrRows(md) {   // [[FAC, prev1 qty, prev1 items, prev2 qty, prev2 items, ...snap qty/items, remark]]
  const rows = MR_FACS.map((f) => [f, ...md.prev.flatMap((p) => [p.v(f).qty, p.v(f).items]), ...md.snaps.flatMap((e) => [md.v(e, f).qty, md.v(e, f).items]), md.lastDays.length ? `ETD ${md.lastDays.join(", ")}` : ""]);
  const tot = ["합계"]; for (let c = 1; c < rows[0].length - 1; c++) tot.push(rows.reduce((a, r) => a + (r[c] || 0), 0)); tot.push("");
  return [...rows, tot];
}
function mrHeads(md) {
  const h1 = ["FAC", ...md.prev.map((p) => `${mrLabel(p.ym)} 요청`), ...md.snaps.map((e) => `${e.day.slice(5).replace("-", "/")} 접수`), "REMARK"];
  return h1;
}
function mrRender() {
  const md = mrModel();
  $("mrInfo").textContent = `기록 ${md.log.length}건 · ${mrLabel(md.T)} ETD가 들어 있는 기록 ${md.snaps.length}건`;
  if (!md.log.length) { $("mrTable").innerHTML = `<tr><td class="l">아직 기록이 없습니다. "주간 리스트 만들기"에서 리스트를 만들면 그날 기준으로 쌓이기 시작합니다.</td></tr>`; $("mrMail").innerHTML = ""; mrLog(md); return; }
  const rows = mrRows(md), h = mrHeads(md);
  $("mrTable").innerHTML = `<tr>${h.map((x, i) => `<th ${i && i < h.length - 1 ? 'colspan="2"' : 'rowspan="2"'}>${esc(x)}</th>`).join("")}</tr><tr>${h.slice(1, -1).map(() => "<th>수량</th><th>품목</th>").join("")}</tr>`
    + rows.map((r, i) => `<tr class="${i === rows.length - 1 ? "tot" : ""}">${r.map((c, k) => `<td class="${k === r.length - 1 ? "l" : ""}">${typeof c === "number" ? mrNum(c) : esc(c)}</td>`).join("")}</tr>`).join("");
  $("mrMail").innerHTML = mrMailHtml(md, rows, h);
  mrLog(md);
}
function mrMailHtml(md, rows, h) {
  const d = $("mrDay").value ? parseISO($("mrDay").value) : new Date();
  const td = (c, th) => `<${th ? "th" : "td"} style="border:1px solid #808080;padding:3px 8px;text-align:center;${th ? "background:#2E5C8A;color:#fff;" : ""}">${typeof c === "number" ? mrNum(c) : esc(c)}</${th ? "th" : "td"}>`;
  const table = `<table style="border-collapse:collapse;font-family:'맑은 고딕',Calibri,sans-serif;font-size:10pt"><tr>${h.map((x, i) => `<th ${i && i < h.length - 1 ? 'colspan="2"' : 'rowspan="2"'} style="border:1px solid #808080;padding:3px 8px;background:#2E5C8A;color:#fff">${esc(x)}</th>`).join("")}</tr><tr>${h.slice(1, -1).map(() => td("수량", 1) + td("품목", 1)).join("")}</tr>`
    + rows.map((r, i) => `<tr>${r.map((c) => (i === rows.length - 1 ? td(c).replace("text-align:center;", "text-align:center;background:#BDD7EE;font-weight:bold;") : td(c))).join("")}</tr>`).join("") + "</table>";
  return `부장님 수고 많으십니다.<br>하기 ${d.getMonth() + 1}/${d.getDate()} 기준 공장별 ${mrLabel(md.T)} 선박 요청 현황입니다.<br><br>${table}<br>감사합니다.`;
}
function mrLog(md) {
  $("mrLog").innerHTML = md.log.length ? `<table><tr><th>기록한 날</th><th>ETD</th><th>F1</th><th>F2</th><th>F5</th></tr>${md.log.slice().reverse().map((e) => `<tr><td>${esc(e.day)}</td><td>${esc(e.etd.map((x) => x.day).join(", "))}</td>${MR_FACS.map((f) => `<td>${mrNum(e.fac[f].qty.reduce((a, b) => a + b, 0))}</td>`).join("")}</tr>`).join("")}</table>` : "";
}
function mrXlsx() {
  const md = mrModel(); if (!md.log.length) return toast("기록이 없습니다");
  const rows = mrRows(md), h = mrHeads(md);
  const top = h.flatMap((x, i) => (i && i < h.length - 1 ? [x, ""] : [x])), sub = ["", ...h.slice(1, -1).flatMap(() => ["수량", "품목"]), ""];
  const ws = XLSX.utils.aoa_to_sheet([top, sub, ...rows]);
  const B = { top: { style: "thin" }, bottom: { style: "thin" }, left: { style: "thin" }, right: { style: "thin" } };
  const R = XLSX.utils.decode_range(ws["!ref"]);
  for (let r = R.s.r; r <= R.e.r; r++) for (let c = R.s.c; c <= R.e.c; c++) {
    const a = XLSX.utils.encode_cell({ r, c }); if (!ws[a]) ws[a] = { t: "s", v: "" };
    ws[a].s = { font: { name: "Arial", sz: 9, bold: r < 2 || r === R.e.r, color: { rgb: r < 2 ? "FFFFFF" : "000000" } }, alignment: { horizontal: "center", vertical: "center" }, border: B, ...(r < 2 ? { fill: { fgColor: { rgb: "2E5C8A" } } } : r === R.e.r ? { fill: { fgColor: { rgb: "BDD7EE" } } } : {}) };
    if (typeof ws[a].v === "number") ws[a].z = "#,##0";
  }
  const merges = [{ s: { r: 0, c: 0 }, e: { r: 1, c: 0 } }, { s: { r: 0, c: top.length - 1 }, e: { r: 1, c: top.length - 1 } }];
  for (let i = 1; i < h.length - 1; i++) merges.push({ s: { r: 0, c: 2 * i - 1 }, e: { r: 0, c: 2 * i } });
  ws["!merges"] = merges; ws["!cols"] = top.map((_, i) => ({ wch: i === top.length - 1 ? 30 : 10 }));
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, `${mrLabel(md.T)} 선박 요청`);
  download(new Blob([XLSX.write(wb, { type: "array", bookType: "xlsx" })]), `${mrLabel(md.T)} 선박 요청 현황_${fmtDate(new Date()).replace(/-/g, "")}.xlsx`);
}
function initMonthly() {
  const n = new Date(); $("mrMonth").value = mrShift(mrYm(n.getFullYear(), n.getMonth() + 1), 1); $("mrDay").value = fmtDate(n);
  ["mrMonth", "mrDay"].forEach((id) => $(id).addEventListener("input", mrRender));
  $("btnMrCopy").onclick = async () => {
    const html = $("mrMail").innerHTML; if (!html) return toast("기록이 없습니다");
    try { await navigator.clipboard.write([new ClipboardItem({ "text/html": new Blob([html], { type: "text/html" }), "text/plain": new Blob([$("mrMail").innerText], { type: "text/plain" }) })]); toast("본문을 복사했습니다. Outlook에 붙여넣으세요"); }
    catch { toast("복사가 막혀 있습니다. 아래 미리보기를 직접 골라 복사하세요"); }
  };
  $("btnMrXlsx").onclick = mrXlsx;
  $("btnMrDel").onclick = () => { if (confirm("쌓인 기록을 모두 지울까요? 되돌릴 수 없습니다.")) { store.set(SHIPLOG_LS, []); mrRender(); } };
  mrRender();
}
