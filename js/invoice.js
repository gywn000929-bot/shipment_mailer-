/* 인보이스 수량 대조 (invoice.html)
   인보이스 표와 실제 입고 표를 품번으로 맞춰 차이(DIFF = 입고 − 인보이스)를 보여 주고,
   Invoice Report 엑셀(남효주 양식: No./Description/Part name/Maker/Invoice Q'ty/Received Q'ty/DIFF/Remark/Pallet No.)과
   태국 법인 영문 메일 본문을 만든다. 파일은 브라우저 안에서만 읽는다. */
"use strict";
const IV = { inv: null, rcv: null, rows: [], edits: {} };   // 직접 고친 입고수량·Remark는 이 화면을 연 동안만 (다음 주 인보이스에 섞이지 않게)
const IV_GUESS = {
  key: ["ITEMCD", "PARTNO", "PARTNAME", "PARTNUMBER", "품번", "품목코드", "CODE", "ITEMNO"],
  qty: ["INVOICEQTY", "INVQTY", "QTY", "Q'TY", "QUANTITY", "수량", "입고수량", "RECEIVEDQTY", "RECEIVED"],
  desc: ["DESCRIPTION", "ITEMNM", "ITEMNAME", "품명", "품목명", "DESC"],
  maker: ["MAKER", "메이커", "제조사"],
  pallet: ["PALLETNO", "PALLET", "PLTNO", "파렛트"],
};
const ivN = (s) => clean(s).toUpperCase().replace(/[\s._\-]/g, "");
const ivKey = (s) => clean(s).toUpperCase().replace(/\s+/g, "");

function ivTable(rows) {   // 머리글 줄 찾기: 위 15줄 중 글자 칸이 가장 많은 줄
  let h = 0, best = -1;
  rows.slice(0, 15).forEach((r, i) => { const n = (r || []).filter((c) => clean(c) && isNaN(toNum(c) || NaN)).length; if (n > best) { best = n; h = i; } });
  const head = (rows[h] || []).map((c) => clean(c));
  return { head, body: rows.slice(h + 1).filter((r) => r && r.some((c) => clean(c))) };
}
function ivGuess(head, kind) {
  const hs = head.map(ivN);
  for (const g of IV_GUESS[kind]) { const i = hs.findIndex((h) => h === ivN(g)); if (i >= 0) return i; }
  for (const g of IV_GUESS[kind]) { const i = hs.findIndex((h) => h && h.includes(ivN(g))); if (i >= 0) return i; }
  return -1;
}
function ivPicker(side) {
  const t = IV[side], el = $(side + "Pick");
  if (!t) { el.innerHTML = ""; return; }
  const kinds = side === "inv" ? [["key", "품번"], ["qty", "수량"], ["desc", "품명"], ["maker", "MAKER"], ["pallet", "Pallet No."]] : [["key", "품번"], ["qty", "입고 수량"], ["pallet", "Pallet No."]];
  el.innerHTML = kinds.map(([k, lb]) => `<label>${lb}<select data-side="${side}" data-k="${k}"><option value="-1">(없음)</option>${t.head.map((h, i) => `<option value="${i}" ${t.col[k] === i ? "selected" : ""}>${esc(h || `열 ${i + 1}`)}</option>`).join("")}</select></label>`).join("");
}
function ivSet(side, rows, name) {
  const t = ivTable(rows);
  t.col = Object.fromEntries(Object.keys(IV_GUESS).map((k) => [k, ivGuess(t.head, k)]));
  t.name = name; IV[side] = t; ivPicker(side); ivBuild();
}
async function ivFile(side, f) {
  try {
    const wb = XLSX.read(await f.arrayBuffer(), { type: "array", cellDates: true });
    ivSet(side, sheetRows(wb, wb.SheetNames[0]), f.name);
    toast(`${f.name}: ${IV[side].body.length}줄을 읽었습니다`);
  } catch (e) { console.error(e); toast(`${f.name}: 읽지 못했습니다 (${e.message || e})`); }
}
function ivPaste(side) {
  const v = $(side + "Paste").value; if (!v.trim()) return;
  ivSet(side, v.split(/\r?\n/).filter((l) => l.trim()).map((l) => l.split("\t")), "붙여넣은 표");
}
function ivBuild() {
  const inv = IV.inv; IV.rows = [];
  if (!inv || inv.col.key < 0) { ivRender(); return; }
  const map = new Map();
  for (const r of inv.body) {
    const k = ivKey(r[inv.col.key]); if (!k) continue;
    const x = map.get(k) || { key: k, part: clean(r[inv.col.key]), desc: inv.col.desc >= 0 ? clean(r[inv.col.desc]) : "", maker: inv.col.maker >= 0 ? clean(r[inv.col.maker]) : "", inv: 0, rcv: null, pallet: inv.col.pallet >= 0 ? clean(r[inv.col.pallet]) : "" };
    x.inv += inv.col.qty >= 0 ? toNum(r[inv.col.qty]) : 0; map.set(k, x);
  }
  const rcv = IV.rcv;
  if (rcv && rcv.col.key >= 0 && rcv.col.qty >= 0) {
    for (const r of rcv.body) {
      const k = ivKey(r[rcv.col.key]); if (!k) continue;
      const x = map.get(k) || { key: k, part: clean(r[rcv.col.key]), desc: "", maker: "", inv: 0, rcv: null, pallet: "", extra: true };
      x.rcv = (x.rcv || 0) + toNum(r[rcv.col.qty]);
      if (!x.pallet && rcv.col.pallet >= 0) x.pallet = clean(r[rcv.col.pallet]);
      map.set(k, x);
    }
  }
  IV.rows = [...map.values()];
  for (const x of IV.rows) { const e = IV.edits[x.key]; if (e) { if (e.rcv != null && e.rcv !== "") x.rcv = toNum(e.rcv); if (e.remark != null) x.remark = e.remark; if (e.pallet) x.pallet = e.pallet; } }
  ivRender();
}
const ivDiff = (x) => (x.rcv == null ? null : x.rcv - x.inv);
function ivRender() {
  const only = $("ivOnlyDiff").checked, rows = IV.rows.filter((x) => !only || ivDiff(x));
  const difs = IV.rows.filter((x) => ivDiff(x)), noRcv = IV.rows.filter((x) => x.rcv == null);
  $("ivInfo").textContent = IV.rows.length ? `${IV.rows.length}품목` : "인보이스를 넣으면 여기에 나옵니다";
  $("ivSum").innerHTML = IV.rows.length ? `<span>인보이스 <b>${IV.rows.reduce((a, x) => a + x.inv, 0).toLocaleString()}</b></span><span>입고 <b>${IV.rows.reduce((a, x) => a + (x.rcv || 0), 0).toLocaleString()}</b></span><span>차이 있는 품목 <b style="color:#C00000">${difs.length}</b></span>${noRcv.length ? `<span>입고 수량 없음 <b>${noRcv.length}</b></span>` : ""}` : "";
  $("ivGrid").innerHTML = `<tr><th>No.</th><th>Description</th><th>Part name</th><th>Maker</th><th>Invoice Q'ty</th><th>Received Q'ty</th><th>DIFF</th><th>Remark</th><th>Pallet No.</th></tr>`
    + rows.map((x, i) => { const d = ivDiff(x); return `<tr class="${d ? "" : "same"}"><td class="c">${i + 1}</td><td>${esc(x.desc)}</td><td>${esc(x.part)}${x.extra ? ' <span class="tag no">인보이스에 없음</span>' : ""}</td><td>${esc(x.maker)}</td><td class="n">${x.inv.toLocaleString()}</td>`
      + `<td><input class="q" data-key="${esc(x.key)}" data-f="rcv" value="${x.rcv == null ? "" : x.rcv}" placeholder=" "></td><td class="dif">${d ? (d > 0 ? "+" : "") + d.toLocaleString() : d === 0 ? "" : "?"}</td>`
      + `<td><input data-key="${esc(x.key)}" data-f="remark" value="${esc(x.remark || "")}" style="min-width:220px"></td><td><input data-key="${esc(x.key)}" data-f="pallet" value="${esc(x.pallet || "")}"></td></tr>`; }).join("");
  $("ivMail").textContent = ivMail();
}
function ivMail() {
  const difs = IV.rows.filter((x) => ivDiff(x)); if (!difs.length) return IV.rows.length ? "차이 있는 품목이 없습니다." : "";
  const fac = $("ivFac").value, no = clean($("ivNo").value), me = new URLSearchParams(location.search).get("who") === "kim" ? "Minji" : "Hyoju";
  const lines = difs.map((x, i) => `${i + 1}. ${x.part}${x.desc ? ` (${x.desc})` : ""} : Invoice ${x.inv.toLocaleString()} / Received ${x.rcv.toLocaleString()} / DIFF ${ivDiff(x) > 0 ? "+" : ""}${ivDiff(x).toLocaleString()}${x.pallet ? ` / Pallet ${x.pallet}` : ""}${x.remark ? ` - ${x.remark}` : ""}`);
  return `Subject: [${fac}] Quantity difference${no ? ` - Invoice ${no}` : ""}\n\nDear Ms. Nit,\n\nPlease see the quantity difference between the invoice${no ? ` (${no})` : ""} and the actual receipt below.\nPlease check and let us know.\n\n${lines.join("\n")}\n\nThanks.\nBest Regards,\n${me}.`;
}
function ivXlsx() {   // 남효주 Invoice Report 양식
  const fac = $("ivFac").value, no = clean($("ivNo").value), rows = IV.rows;
  const F = (o = {}) => ({ font: { name: "Arial", sz: 10, ...(o.font || {}) }, alignment: { vertical: "center", ...(o.al || {}) }, border: ["top", "bottom", "left", "right"].reduce((a, k) => ({ ...a, [k]: { style: "thin", color: { rgb: "808080" } } }), {}), ...(o.fill ? { fill: { fgColor: { rgb: o.fill } } } : {}) });
  const head = ["No.", "Description", "Part name", "Maker", "Invoice Q'ty", "Received Q'ty", "DIFF", "Remark", "Pallet No."];
  const hFill = ["C6D9B0", "C6D9B0", "C6D9B0", "C6D9B0", "D9D9D9", "D9D9D9", "BFBFBF", "FFFF00", "FFFF00"];
  const ws = {}, put = (r, c, v, s) => { ws[XLSX.utils.encode_cell({ r, c })] = { ...v, s }; };
  put(0, 0, { t: "s", v: `${fac} Invoice Report${no ? ` - ${no}` : ""} (${fmtDate(new Date())})` }, F({ fill: "2E5C8A", font: { bold: true, sz: 12, color: { rgb: "FFFFFF" } } }));
  for (let c = 1; c < 9; c++) put(0, c, { t: "s", v: "" }, F({ fill: "2E5C8A" }));
  head.forEach((h, c) => put(1, c, { t: "s", v: h }, F({ fill: hFill[c], font: { bold: true }, al: { horizontal: "center" } })));
  rows.forEach((x, i) => {
    const r = i + 2, n = (v) => ({ t: "n", v, z: "#,##0" });
    put(r, 0, { t: "n", v: i + 1 }, F({ al: { horizontal: "center" } }));
    put(r, 1, { t: "s", v: x.desc }, F()); put(r, 2, { t: "s", v: x.part }, F()); put(r, 3, { t: "s", v: x.maker }, F());
    put(r, 4, n(x.inv), F()); put(r, 5, x.rcv == null ? { t: "s", v: "" } : n(x.rcv), F());
    put(r, 6, { t: "n", f: `F${r + 1}-E${r + 1}`, v: x.rcv == null ? 0 : x.rcv - x.inv, z: "#,##0;-#,##0;\"\"" }, F({ font: { bold: true, color: { rgb: "FF0000" } } }));
    put(r, 7, { t: "s", v: x.remark || "" }, F()); put(r, 8, { t: "s", v: x.pallet || "" }, F({ al: { horizontal: "center" } }));
  });
  const t = rows.length + 2, last = rows.length + 2;
  put(t, 0, { t: "s", v: "Total" }, F({ fill: "BDD7EE", font: { bold: true } }));
  for (let c = 1; c < 9; c++) {
    const col = "ABCDEFGHI"[c];
    if (c >= 4 && c <= 6) put(t, c, { t: "n", f: rows.length ? `SUM(${col}3:${col}${last})` : "0", v: 0, z: "#,##0" }, F({ fill: "BDD7EE", font: { bold: true, ...(c === 6 ? { color: { rgb: "FF0000" } } : {}) } }));
    else put(t, c, { t: "s", v: "" }, F({ fill: "BDD7EE" }));
  }
  ws["!ref"] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: t, c: 8 } });
  ws["!merges"] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 8 } }];
  ws["!cols"] = [5, 26, 12, 10, 13, 14, 11, 40, 11].map((wch) => ({ wch }));
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "Invoice Report");
  return wb;
}
function initInvoice() {
  for (const side of ["inv", "rcv"]) {
    bindDrop(side === "inv" ? "dropInv" : "dropRcv", side + "File", side + "Name");
    $(side + "File").addEventListener("change", (e) => { const f = e.target.files[0]; if (f) ivFile(side, f); });
    $(side + "Paste").addEventListener("input", () => ivPaste(side));
    $(side + "Pick").addEventListener("change", (e) => { const s = e.target; if (!s.dataset.k) return; IV[side].col[s.dataset.k] = +s.value; ivBuild(); });
  }
  $("ivGrid").addEventListener("change", (e) => {
    const t = e.target; if (!t.dataset.key) return;
    const ed = IV.edits[t.dataset.key] = IV.edits[t.dataset.key] || {}; ed[t.dataset.f] = t.value;
    ivBuild();
  });
  ["ivFac", "ivNo"].forEach((id) => $(id).addEventListener("input", () => { $("ivMail").textContent = ivMail(); }));
  $("ivOnlyDiff").addEventListener("change", ivRender);
  $("btnIvXlsx").onclick = () => { if (!IV.rows.length) return toast("인보이스를 먼저 넣으세요"); const no = clean($("ivNo").value); download(new Blob([XLSX.write(ivXlsx(), { type: "array", bookType: "xlsx" })]), safeName(`${$("ivFac").value} Invoice Report${no ? " " + no : ""}_${fmtDate(new Date()).replace(/-/g, "")}.xlsx`)); };
  $("btnIvMail").onclick = async () => { const m = ivMail(); if (!m) return toast("차이 있는 품목이 없습니다"); try { await navigator.clipboard.writeText(m); toast("메일 본문을 복사했습니다"); } catch { toast("복사하지 못했습니다"); } };
  $("btnIvClear").onclick = () => { IV.inv = IV.rcv = null; IV.rows = []; IV.edits = {}; ["invPaste", "rcvPaste"].forEach((id) => { $(id).value = ""; }); ["invName", "rcvName"].forEach((id) => { $(id).textContent = "아직 없음"; }); ivPicker("inv"); ivPicker("rcv"); ivRender(); };
  ivRender();
}
