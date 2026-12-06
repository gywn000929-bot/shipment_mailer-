/* KET 대기건 · 파렛트 정리 (ket.html)
   - 넣는 파일: 전산 출고/대기 목록(품목명 + 수량), 지난번에 이 화면에서 받은 정리 엑셀(파렛트 칸 포함), 손으로 만든 예전 정리표
   - 같은 품목은 한 줄로 합친다: 끝 공백, " (K)", " (KET)" 를 지우고 대문자로 비교 (예: "ST710246-2 " = "ST710246-2 (K)")
   - 공장: F5는 따로, F1·F2는 함께 (예전 표처럼 "F1,2" / "f5" 시트). 공장 칸이 없으면 공장 없이
   - 합계 = 파렛트 칸 합, 차이 = 대기수량 − 합계, 해당 파렛트 = 수량이 있는 파렛트 번호
   - 새 대기 목록을 넣으면: 지난주 대기 ← 지금 대기, 대기 ← 새 수량. 파렛트 칸은 그대로 두고 차이로 확인 */
"use strict";
const KET_LS = "ket_pallet_v1";
const KET = store.get(KET_LS, { pallets: [], items: [], at: "" });
const NAME_H = ["품목명(C)", "품목명△", "품목명", "ITEMNM", "PARTNAME", "품명"];
const QTY_H = ["이번주대기수량(업데이트)", "대기수량", "출고대기", "출고수량합계합계", "출고수량합계", "출고수량", "미납수량합계", "미납수량", "수량"];
const SUM_H = ["SUM", "합계", "TOTAL"];
const STOP_H = ["SUM", "합계", "TOTAL", "선박출하", "REMAIN", "확인품목", "해당파렛트", "DIFF", "차이"];
const hk = (v) => clean(v).replace(/\s+/g, "").toUpperCase();
const ketKey = (nm) => clean(nm).replace(/\s*\((K|KET)\)\s*$/i, "").replace(/\s*\((K|KET)\)\s*$/i, "").replace(/\s+/g, " ").trim().toUpperCase();
const ketShow = (nm) => clean(nm).replace(/\s*\((K|KET)\)\s*$/i, "").replace(/\s*\((K|KET)\)\s*$/i, "").replace(/\s+/g, " ").trim();
const facGroup = (v) => {
  const s = hk(v);
  if (!s) return "";
  if (/^(F5|1150)$/.test(s)) return "F5";
  if (/^(F1|F2|1010|1060|F1,2|F12)$/.test(s)) return "F1·F2";
  return "";
};
const rowKey = (it) => `${it.fac}|${ketKey(it.nm)}`;
const saveKet = () => { KET.at = new Date().toISOString(); store.set(KET_LS, KET); };
const fmt = (n) => (n == null || n === "" ? "" : Number(n).toLocaleString());

// ---------------------------------------------------------------- 파일 읽기
function findHeader(rows) {
  for (let i = 0; i < Math.min(15, rows.length); i++) {
    const h = (rows[i] || []).map(hk);
    const cN = h.findIndex((c) => NAME_H.map(hk).includes(c));
    if (cN < 0) continue;
    let cQ = -1;
    for (const q of QTY_H) { cQ = h.findIndex((c, k) => k !== cN && (c === hk(q) || (q === "대기수량" && c.endsWith("대기수량") && !c.startsWith("지난주")))); if (cQ >= 0) break; }
    if (cQ < 0) continue;
    return { i, h, cN, cQ };
  }
  return null;
}
function readSheet(file, sn, rows) {
  const f = findHeader(rows);
  if (!f) return null;
  const { i, h, cN, cQ } = f;
  const cFac = h.findIndex((c) => ["FAC", "수주처", "출고처코드", "공장"].includes(c));
  const cPal = h.findIndex((c) => c === "PALLETNO" || c === "파렛트번호" || c === "파레트번호");
  const cPrev = h.findIndex((c) => c === "지난주대기수량" || c === "지난주대기");
  // 파렛트 칸: 수량 칸 다음부터 SUM/합계 전까지 (21, 22 … 미정, 에어)
  const pcols = [];
  const cSum = h.findIndex((c, k) => k > cQ && SUM_H.includes(c));
  if (cSum > cQ) for (let k = cQ + 1; k < cSum; k++) if (h[k] && !STOP_H.includes(h[k]) && k !== cFac && k !== cPrev) pcols.push({ k, name: clean(rows[i][k]) });
  const facFromSheet = facGroup(/F5/i.test(sn) ? "F5" : /F1|F2/i.test(sn) ? "F1" : "");
  const items = [];
  for (let r = i + 1; r < rows.length; r++) {
    const row = rows[r] || [], nm = clean(row[cN]);
    if (!nm || /^(합계|총\s*합계|TTL|TOTAL)$/i.test(nm)) continue;
    const it = { nm, fac: cFac >= 0 ? facGroup(row[cFac]) : facFromSheet, wait: toNum(row[cQ]), alloc: {} };
    if (cPrev >= 0 && clean(row[cPrev]) !== "") it.prev = toNum(row[cPrev]);
    for (const p of pcols) { const v = toNum(row[p.k]); if (v) it.alloc[p.name] = v; }
    if (cPal >= 0 && clean(row[cPal])) it.alloc[clean(row[cPal])] = (it.alloc[clean(row[cPal])] || 0) + it.wait;
    items.push(it);
  }
  return { file, sheet: sn, items, pallets: pcols.map((p) => p.name).concat(cPal >= 0 ? uniq(items.flatMap((x) => Object.keys(x.alloc))) : []), kind: pcols.length ? "정리표" : "대기 목록" };
}
function mergeRows(items) {   // 같은 품목(공장 묶음 같음)은 더한다
  const m = new Map();
  for (const it of items) {
    const k = rowKey(it), x = m.get(k);
    if (!x) { m.set(k, { ...it, nm: ketShow(it.nm), alloc: { ...it.alloc } }); continue; }
    x.wait += it.wait; if (it.prev != null) x.prev = (x.prev || 0) + it.prev;
    for (const [p, v] of Object.entries(it.alloc)) x.alloc[p] = (x.alloc[p] || 0) + v;
  }
  return [...m.values()];
}
const palSort = (a, b) => { const na = /^\d+$/.test(a), nb = /^\d+$/.test(b); return na && nb ? a - b : na ? -1 : nb ? 1 : a.localeCompare(b, "ko"); };
async function ketAddFiles(files) {
  const got = [];
  for (const f of files) {
    try {
      const wb = XLSX.read(await f.arrayBuffer(), { type: "array", cellDates: true });
      for (const sn of wb.SheetNames) { const r = readSheet(f.name, sn, sheetRows(wb, sn)); if (r && r.items.length) got.push(r); }
    } catch (e) { console.error(e); toast(`${f.name}: 읽지 못했습니다 (${e.message || e})`); }
  }
  if (!got.length) { toast("품목명·수량 칸이 있는 표를 찾지 못했습니다"); return; }
  // 시트가 여러 장이면 고르게 한다(예전 정리 파일은 '이전', '이후', '업데이트결과' 등)
  KET._pending = got; renderPick();
}
function applyPick(idx, mode) {
  const src = KET._pending[idx], rows = mergeRows(src.items);
  if (mode === "replace" || !KET.items.length) {
    KET.items = rows; KET.pallets = uniq([...src.pallets, ...rows.flatMap((r) => Object.keys(r.alloc))]).sort(palSort);
  } else {   // 이번 주 대기로 바꾸기: 파렛트 칸은 유지
    const old = new Map(KET.items.map((x) => [rowKey(x), x])), seen = new Set();
    for (const r of rows) {
      const k = rowKey(r), o = old.get(k); seen.add(k);
      if (o) { o.prev = o.wait; o.wait = r.wait; o.gone = false; for (const [p, v] of Object.entries(r.alloc)) o.alloc[p] = v; }
      else KET.items.push({ ...r, prev: 0, isNew: true });
    }
    for (const [k, o] of old) if (!seen.has(k)) { o.prev = o.wait; o.wait = 0; o.gone = true; }
    KET.pallets = uniq([...KET.pallets, ...rows.flatMap((r) => Object.keys(r.alloc))]).sort(palSort);
  }
  KET._pending = null; saveKet(); renderPick(); renderKet();
  toast(`${src.sheet}: ${rows.length}개 품목을 ${mode === "replace" || !KET.items.length ? "불러왔습니다" : "이번 주 대기로 바꿨습니다"}`);
}

// ---------------------------------------------------------------- 계산·화면
const sumOf = (it) => KET.pallets.reduce((a, p) => a + (toNum(it.alloc[p]) || 0), 0);
const palsOf = (it) => KET.pallets.filter((p) => toNum(it.alloc[p])).join(", ");
function sortItems() { KET.items.sort((a, b) => (a.fac || "").localeCompare(b.fac || "") || ketKey(a.nm).localeCompare(ketKey(b.nm))); }
function renderPick() {
  const p = KET._pending, el = $("ketPick");
  if (!p) { el.style.display = "none"; return; }
  el.style.display = "";
  const has = KET.items.length > 0;
  el.innerHTML = `<b>어느 표를 쓸까요?</b> ${has ? "지금 표가 있으니 <b>이번 주 대기로 바꾸기</b>(파렛트 칸은 그대로)나 <b>새로 시작</b> 중에 고르세요." : ""}`
    + `<table><tr><th>파일</th><th>시트</th><th>종류</th><th>품목</th><th>파렛트 칸</th><th></th></tr>`
    + p.map((s, i) => `<tr><td>${esc(s.file)}</td><td>${esc(s.sheet)}</td><td>${s.kind}</td><td>${mergeRows(s.items).length}</td><td>${esc(s.pallets.join(", ") || "-")}</td><td>`
      + (has ? `<button class="sm pri" data-pick="${i}" data-mode="update">이번 주 대기로 바꾸기</button> <button class="sm" data-pick="${i}" data-mode="replace">새로 시작</button>` : `<button class="sm pri" data-pick="${i}" data-mode="replace">이 표 쓰기</button>`)
      + `</td></tr>`).join("") + `</table><div class="btns"><button class="sm" id="ketPickCancel">취소</button></div>`;
}
function renderKet() {
  sortItems();
  const q = clean($("ketQ").value).toUpperCase(), f = $("ketF").value, showPrev = KET.items.some((x) => x.prev != null);
  const rows = KET.items.map((it, i) => ({ it, i, sum: sumOf(it) })).filter(({ it, sum }) => (!q || ketKey(it.nm).includes(q))
    && (f === "all" || (f === "dif" && sum !== it.wait) || (f === "none" && !sum && it.wait) || (f === "chg" && it.prev != null && it.prev !== it.wait)));
  const head = `<tr><th class="stick">품목명</th><th>공장</th>${showPrev ? "<th>지난주 대기</th>" : ""}<th>대기수량</th>`
    + KET.pallets.map((p) => `<th>${esc(p)} <a href="#" data-delpal="${esc(p)}" title="이 파렛트 칸 지우기" style="color:#9ca3af;text-decoration:none">×</a></th>`).join("")
    + `<th>합계</th><th>차이</th><th>해당 파렛트</th><th></th></tr>`;
  const body = rows.map(({ it, i, sum }) => {
    const d = it.wait - sum, cls = it.gone ? "gone" : d < 0 ? "neg" : d ? "dif" : "";
    return `<tr class="${cls}"><td class="stick">${esc(it.nm)}${it.isNew ? ' <span class="tag">새 품목</span>' : ""}${it.gone ? ' <span class="tag no">대기에서 빠짐</span>' : ""}</td><td class="c">${esc(it.fac || "")}</td>`
      + (showPrev ? `<td class="n">${fmt(it.prev)}</td>` : "") + `<td class="n"><input class="q" data-w="${i}" value="${it.wait || ""}" placeholder=" "></td>`
      + KET.pallets.map((p) => `<td><input class="q" data-i="${i}" data-p="${esc(p)}" value="${it.alloc[p] || ""}" placeholder=" "></td>`).join("")
      + `<td class="n"><b>${fmt(sum)}</b></td><td class="n">${d ? `<b>${fmt(d)}</b>` : "0"}</td><td>${esc(palsOf(it))}</td><td><a href="#" data-del="${i}" title="이 줄 지우기" style="color:#9ca3af;text-decoration:none">×</a></td></tr>`;
  }).join("");
  $("ketGrid").innerHTML = KET.items.length ? head + body : "";
  const all = KET.items, dif = all.filter((x) => sumOf(x) !== x.wait).length, none = all.filter((x) => x.wait && !sumOf(x)).length;
  const per = KET.pallets.map((p) => `${esc(p)}${/^\d+$/.test(p) ? "번" : ""} ${fmt(all.reduce((a, x) => a + toNum(x.alloc[p]), 0))}`).join(" · ");
  $("ketSum").innerHTML = all.length ? `품목 <b>${all.length}</b>개 · 대기 합계 <b>${fmt(all.reduce((a, x) => a + x.wait, 0))}</b> · 파렛트에 담은 합계 <b>${fmt(all.reduce((a, x) => a + sumOf(x), 0))}</b>`
    + ` · <span class="${dif ? "warn" : ""}">차이 있는 품목 <b>${dif}</b></span> · 아직 파렛트 없는 품목 <b>${none}</b>`
    + (per ? `<div class="hint">파렛트별: ${per}</div>` : "") + (KET.at ? `<div class="hint">자동 저장됨 ${koStamp(KET.at)}</div>` : "") : "아직 표가 없습니다. 위에 파일을 넣으세요.";
  $("ketOut").style.display = all.length ? "" : "none";
}

// ---------------------------------------------------------------- 엑셀
function ketWorkbook() {
  const thin = { style: "thin", color: { rgb: "000000" } }, border = { top: thin, bottom: thin, left: thin, right: thin };
  const cell = (v, o = {}) => { const c = { v: v == null ? "" : v, t: typeof v === "number" ? "n" : "s", s: { border, font: { name: "맑은 고딕", sz: 10, bold: !!o.b }, alignment: { horizontal: o.al || (typeof v === "number" ? "right" : "left"), vertical: "center" } } }; if (o.bg) c.s.fill = { patternType: "solid", fgColor: { rgb: o.bg } }; if (c.t === "n") c.z = "#,##0;[Red]-#,##0;"; return c; };
  const showPrev = KET.items.some((x) => x.prev != null), P = KET.pallets;
  const hdr = ["품목명", "공장", ...(showPrev ? ["지난주 대기"] : []), "대기수량", ...P, "합계", "차이", "해당 파렛트"];
  const aoa = [hdr.map((h) => cell(h, { b: true, al: "center", bg: "D9E1F2" }))];
  for (const it of KET.items) {
    const s = sumOf(it), d = it.wait - s, bg = d < 0 ? "FFC7CE" : d ? "FFF2CC" : undefined;
    aoa.push([cell(it.nm, { bg }), cell(it.fac || "", { al: "center", bg }), ...(showPrev ? [cell(it.prev == null ? "" : it.prev, { bg })] : []), cell(it.wait, { b: true, bg }),
      ...P.map((p) => cell(toNum(it.alloc[p]) || "", { bg })), cell(s, { b: true, bg }), cell(d, { bg }), cell(palsOf(it), { bg })]);
  }
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws["!cols"] = hdr.map((h, k) => ({ wch: k === 0 ? 24 : h === "해당 파렛트" ? 18 : 11 }));
  ws["!autofilter"] = { ref: XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: aoa.length - 1, c: hdr.length - 1 } }) };
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "정리");
  // 파렛트별: 번호마다 담긴 품목과 수량 (포장·점검용)
  const pa = [[cell("파렛트", { b: true, bg: "D9E1F2" }), cell("품목명", { b: true, bg: "D9E1F2" }), cell("공장", { b: true, bg: "D9E1F2" }), cell("수량", { b: true, bg: "D9E1F2" })]];
  for (const p of P) {
    const its = KET.items.filter((x) => toNum(x.alloc[p]));
    for (const x of its) pa.push([cell(p, { al: "center" }), cell(x.nm), cell(x.fac || "", { al: "center" }), cell(toNum(x.alloc[p]))]);
    if (its.length) pa.push([cell(p, { al: "center", b: true, bg: "F2F2F2" }), cell("소계", { b: true, bg: "F2F2F2" }), cell("", { bg: "F2F2F2" }), cell(its.reduce((a, x) => a + toNum(x.alloc[p]), 0), { b: true, bg: "F2F2F2" })]);
  }
  const ws2 = XLSX.utils.aoa_to_sheet(pa); ws2["!cols"] = [{ wch: 8 }, { wch: 26 }, { wch: 8 }, { wch: 12 }];
  XLSX.utils.book_append_sheet(wb, ws2, "파렛트별");
  return wb;
}
function ketFileName() { const d = new Date(); return `KET 대기건 정리_${pad2(d.getMonth() + 1)}${pad2(d.getDate())}.xlsx`; }

// ---------------------------------------------------------------- 묶기
function initKet() {
  bindDrop("dropKet", "ketFiles", "ketName");
  $("ketFiles").addEventListener("change", () => { ketAddFiles([...$("ketFiles").files]); $("ketFiles").value = ""; });
  $("ketPick").addEventListener("click", (e) => {
    const b = e.target.closest("button"); if (!b) return;
    if (b.id === "ketPickCancel") { KET._pending = null; renderPick(); return; }
    if (b.dataset.pick != null) applyPick(+b.dataset.pick, b.dataset.mode);
  });
  $("ketGrid").addEventListener("change", (e) => {
    const t = e.target;
    if (t.dataset.w != null) { KET.items[+t.dataset.w].wait = toNum(t.value); }
    else if (t.dataset.i != null) { const it = KET.items[+t.dataset.i], v = toNum(t.value); if (v) it.alloc[t.dataset.p] = v; else delete it.alloc[t.dataset.p]; }
    else return;
    saveKet(); const y = $("ketWrap").scrollTop, x = $("ketWrap").scrollLeft; renderKet(); $("ketWrap").scrollTop = y; $("ketWrap").scrollLeft = x;
  });
  $("ketGrid").addEventListener("click", (e) => {
    const a = e.target.closest("a"); if (!a) return; e.preventDefault();
    if (a.dataset.del != null) { const it = KET.items[+a.dataset.del]; if (confirm(`${it.nm} 줄을 지울까요?`)) { KET.items.splice(+a.dataset.del, 1); saveKet(); renderKet(); } }
    if (a.dataset.delpal != null) { const p = a.dataset.delpal; if (confirm(`${p} 파렛트 칸을 지울까요? 이 칸에 적은 수량도 지워집니다.`)) { KET.pallets = KET.pallets.filter((x) => x !== p); KET.items.forEach((x) => delete x.alloc[p]); saveKet(); renderKet(); } }
  });
  $("ketQ").addEventListener("input", renderKet); $("ketF").addEventListener("change", renderKet);
  $("btnAddPal").onclick = () => {
    const last = KET.pallets.filter((p) => /^\d+$/.test(p)).map(Number).pop();
    const p = clean(prompt("새 파렛트 번호(또는 '미정', '에어')", last ? String(last + 1) : "1"));
    if (!p) return; if (KET.pallets.includes(p)) { toast("이미 있는 번호입니다"); return; }
    KET.pallets.push(p); KET.pallets.sort(palSort); saveKet(); renderKet();
  };
  $("btnAddItem").onclick = () => {
    const nm = clean(prompt("품목명", "")); if (!nm) return;
    const fac = facGroup(prompt("공장 (F1, F2, F5 / 모르면 비워 두기)", "") || "");
    const it = { nm: ketShow(nm), fac, wait: toNum(prompt("대기수량", "0")), alloc: {} };
    if (KET.items.some((x) => rowKey(x) === rowKey(it))) { toast("이미 있는 품목입니다"); return; }
    KET.items.push(it); saveKet(); renderKet();
  };
  $("btnDropGone").onclick = () => { const n = KET.items.filter((x) => x.gone && !sumOf(x)).length; KET.items = KET.items.filter((x) => !(x.gone && !sumOf(x))); saveKet(); renderKet(); toast(`대기에서 빠진 품목 ${n}개를 지웠습니다 (파렛트 수량이 남은 줄은 그대로)`); };
  $("btnKetDl").onclick = () => download(new Blob([XLSX.write(ketWorkbook(), { type: "array", bookType: "xlsx" })]), ketFileName());
  $("btnKetClear").onclick = () => { if (!confirm("표를 모두 비울까요? (먼저 엑셀로 받아 두세요)")) return; KET.items = []; KET.pallets = []; saveKet(); renderKet(); };
  renderKet();
}
