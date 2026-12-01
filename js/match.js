/* 업체 미납 대사 (match.html)
   A. 대아 미납 목록: 전산 발주 미납 조회 엑셀(.xls 그대로). 머리글에 "미납수량"이 있는 표.
   B. 업체 잔량: 업체가 보낸 수주서·미납 표(파일 또는 붙여넣기). 품목명 칸과 잔량 칸을 고른다.
   → 품목별로 대아 미납 합계 ↔ 업체 잔량을 맞대 보고, 차이·납기 지난 건·한쪽에만 있는 품목을 보여 준다.
   품목명 비교: 대문자, 공백·하이픈·괄호 무시. 그래도 안 맞으면 직접 짝지어 주면 이 PC가 업체별로 기억한다. */
"use strict";
const MT_LS = "match_alias_v1";
const MT = { a: null, b: null, bSrc: null, out: null };
const MT_ALIAS = store.get(MT_LS, {});   // { 업체: { 대아품목키: 업체품목키 } }
const mk = (s) => clean(s).toUpperCase().replace(/[\s\-_.()[\]]/g, "");
const mkLoose = (s) => mk(clean(s).replace(/\([^)]*\)\s*$/, ""));   // 끝 괄호(메이커) 떼고
const nf = (n) => (n == null ? "" : Number(n).toLocaleString());
const CODE_RE = /^[A-Z]\d{3}-\d{4,}/i;
const mtDate = (v) => { const d = toDate(v); return d && !isNaN(d) ? d : null; };
const dstr = (d) => (d ? fmtDate(d) : "");

// ---------------------------------------------------------------- A. 대아 미납
function parseUnpaid(wb, fileName) {
  for (const sn of wb.SheetNames) {
    const rows = sheetRows(wb, sn);
    for (let h = 0; h < Math.min(40, rows.length); h++) {
      const hd = (rows[h] || []).map(norm);
      if (!hd.some((c) => c === "미납수량" || c === "미납수량합계")) continue;
      const at = (...ns) => { for (const n of ns) { const i = hd.indexOf(norm(n)); if (i >= 0) return i; } return -1; };
      const cQ = at("미납수량", "미납수량합계"), cNm = at("품목명", "품명", "품목명△"), cDue = at("납기일자"), cOd = at("발주일자"), cOq = at("발주수량");
      const cPo = at("발주번호"), cSo = at("수주번호"), cV = at("거래처명", "업체명", "거래처"), cSt = at("발주상태");
      const body = rows.slice(h + 1).filter((r) => r && r.some((c) => clean(c)));
      let cCd = at("품목코드", "업체품목코드");
      if (cCd < 0 || !body.some((r) => CODE_RE.test(clean(r[cCd])))) { let best = 0; for (let c = 0; c < hd.length + 3; c++) { const n = body.filter((r) => CODE_RE.test(clean(r[c]))).length; if (n > best) { best = n; cCd = c; } } }
      if (cNm < 0) continue;
      const out = [];
      for (const r of body) {
        const nm = clean(r[cNm]); if (!nm || /합계/.test(nm)) continue;
        out.push({ cd: cCd >= 0 ? clean(r[cCd]) : "", nm, qty: toNum(r[cQ]), due: cDue >= 0 ? mtDate(r[cDue]) : null, od: cOd >= 0 ? mtDate(r[cOd]) : null, oq: cOq >= 0 ? toNum(r[cOq]) : null,
          po: cPo >= 0 ? clean(r[cPo]) : "", so: cSo >= 0 ? clean(r[cSo]) : "", vendor: cV >= 0 ? clean(r[cV]).replace(/\s+/g, " ") : "", st: cSt >= 0 ? clean(r[cSt]) : "" });
      }
      if (out.length) return { file: fileName, sheet: sn, rows: out };
    }
  }
  throw new Error(`${fileName}: 머리글에 "미납수량"이 있는 표를 찾지 못했습니다.`);
}

// ---------------------------------------------------------------- B. 업체 표
function tablesOf(wb) {   // 시트마다 머리글 줄(글자가 3칸 이상인 첫 줄)
  const out = [];
  for (const sn of wb.SheetNames) {
    const rows = sheetRows(wb, sn);
    const h = rows.findIndex((r, i) => i < 30 && r && r.filter((c) => clean(c) && isNaN(toNum(c) || NaN)).length >= 2);
    if (h >= 0) out.push({ sheet: sn, rows, h });
  }
  return out;
}
function pastedTable(text) {
  const rows = text.split(/\r?\n/).filter((l) => l.trim()).map((l) => l.split("\t"));
  return rows.length ? [{ sheet: "붙여넣기", rows, h: 0 }] : [];
}
function guessCols(t) {
  const hd = (t.rows[t.h] || []).map(norm);
  const find = (re) => hd.findIndex((c) => re.test(c));
  let nm = find(/품목명|품명|품번|partname|itemnm|item|모델|규격/), q = find(/잔량|미납|잔여|balance|bal|remain/);
  if (q < 0) q = find(/수량|qty|q'ty/);
  if (nm < 0) nm = 0;
  return { nm, q, po: find(/발주번호|주문번호|po/) };
}
function renderBPick() {
  const s = MT.bSrc, el = $("mtBCols");
  if (!s) { el.innerHTML = ""; return; }
  const t = s.tables[s.ti], hd = t.rows[t.h] || [], g = s.cols;
  const opt = (sel, allowNone) => (allowNone ? `<option value="-1">(없음)</option>` : "") + hd.map((h, i) => `<option value="${i}" ${i === sel ? "selected" : ""}>${esc(clean(h) || `(${i + 1}번째 칸)`)}</option>`).join("");
  el.innerHTML = `<div class="row">${s.tables.length > 1 ? `<label>시트</label><select id="mtBSheet">${s.tables.map((x, i) => `<option value="${i}" ${i === s.ti ? "selected" : ""}>${esc(x.sheet)}</option>`).join("")}</select>` : ""}
    <label>품목명 칸</label><select id="mtBNm">${opt(g.nm)}</select><label>잔량 칸</label><select id="mtBQ">${opt(g.q)}</select><label>머리글 줄</label><input type="text" id="mtBH" value="${t.h + 1}" style="width:60px"></div>
    <div class="hint">업체 표에서 쓸 칸을 고르세요. 같은 품목이 여러 줄이면 더합니다. 미리 보기: ${esc(t.rows.slice(t.h + 1, t.h + 4).map((r) => `${clean(r[g.nm])} = ${clean(r[g.q])}`).join(" · "))}</div>`;
}
function bRows() {
  const s = MT.bSrc; if (!s) return null;
  const t = s.tables[s.ti], { nm, q } = s.cols; if (q < 0) return null;
  const out = [];
  for (const r of t.rows.slice(t.h + 1)) { const n = clean((r || [])[nm]); if (!n || /^(합계|총합계|TOTAL)$/i.test(n)) continue; out.push({ nm: n, qty: toNum(r[q]) }); }
  return out;
}

// ---------------------------------------------------------------- 대사
function runMatch() {
  if (!MT.a) throw new Error("대아 미납 목록을 넣어 주세요.");
  const B = bRows(); if (!B) throw new Error("업체 표를 넣고 잔량 칸을 골라 주세요.");
  const vend = $("mtVend").value, today = new Date(); today.setHours(0, 0, 0, 0);
  const A = MT.a.rows.filter((r) => !vend || r.vendor === vend);
  const alias = MT_ALIAS[vend || "_"] || {};
  // 대아: 품목별 합 / 업체: 품목별 합
  const aMap = new Map(); for (const r of A) { const k = mk(r.nm), x = aMap.get(k) || { cd: r.cd, nm: r.nm, qty: 0, rows: [] }; x.qty += r.qty; x.rows.push(r); aMap.set(k, x); }
  const bMap = new Map(); for (const r of B) { const k = mk(r.nm), x = bMap.get(k) || { nm: r.nm, qty: 0 }; x.qty += r.qty; bMap.set(k, x); }
  const bLoose = new Map(); for (const [k, x] of bMap) { const l = mkLoose(x.nm); if (!bLoose.has(l)) bLoose.set(l, k); }
  const used = new Set(), items = [];
  for (const [k, a] of aMap) {
    let bk = alias[k] && bMap.has(alias[k]) ? alias[k] : bMap.has(k) ? k : bLoose.get(mkLoose(a.nm)) || null, how = alias[k] ? "직접 짝" : bk === k ? "같음" : bk ? "비슷함" : "";
    if (bk && used.has(bk)) { bk = null; how = ""; }
    if (bk) used.add(bk);
    const b = bk ? bMap.get(bk) : null, d = b ? a.qty - b.qty : null;
    const late = a.rows.filter((r) => r.due && r.due < today && r.qty > 0);
    items.push({ key: k, cd: a.cd, nm: a.nm, bnm: b ? b.nm : "", how, aq: a.qty, bq: b ? b.qty : null, d, late, rows: a.rows,
      verdict: !b ? "업체 표에 없음" : d === 0 ? "일치" : d > 0 ? "대아 미납이 더 많음" : "업체 잔량이 더 많음" });
  }
  const onlyB = [...bMap].filter(([k]) => !used.has(k)).map(([, x]) => x).filter((x) => x.qty);
  const lateRows = A.filter((r) => r.due && r.due < today && r.qty > 0).map((r) => ({ ...r, days: Math.round((today - r.due) / 86400000) })).sort((x, y) => y.days - x.days);
  items.sort((x, y) => (x.verdict === "일치") - (y.verdict === "일치") || x.nm.localeCompare(y.nm));
  MT.out = { vend, items, onlyB, lateRows, bNames: [...bMap.values()].map((x) => x.nm) };
}
function renderMatch() {
  const o = MT.out, el = $("mtOut");
  if (!o) { el.innerHTML = ""; $("mtDlWrap").style.display = "none"; return; }
  const bad = o.items.filter((x) => x.verdict !== "일치");
  const opts = (sel) => `<option value="">(짝 없음)</option>` + o.bNames.map((n) => `<option value="${esc(mk(n))}" ${mk(n) === sel ? "selected" : ""}>${esc(n)}</option>`).join("");
  el.innerHTML = `<div class="box">품목 <b>${o.items.length}</b>개 중 <span class="${bad.length ? "warn" : ""}"><b>${bad.length}</b>개 불일치</span> · 업체 표에만 있는 품목 <b>${o.onlyB.length}</b>개 · 납기 지난 미납 <b>${o.lateRows.length}</b>건`
    + ` · 대아 미납 합계 <b>${nf(o.items.reduce((a, x) => a + x.aq, 0))}</b> / 업체 잔량 합계 <b>${nf(o.items.reduce((a, x) => a + (x.bq || 0), 0) + o.onlyB.reduce((a, x) => a + x.qty, 0))}</b></div>`
    + `<h3 style="margin:14px 0 4px;font-size:15px">품목별 대사</h3><div class="gwrap"><table class="grid"><tr><th class="stick">품목명(대아)</th><th>품목코드</th><th>업체 표기</th><th>대아 미납</th><th>업체 잔량</th><th>차이</th><th>판정</th><th>납기 지난 건</th></tr>`
    + o.items.map((x, i) => `<tr class="${x.verdict === "일치" ? "" : x.bq == null || x.d < 0 ? "neg" : "dif"}"><td class="stick">${esc(x.nm)}</td><td>${esc(x.cd)}</td>`
      + `<td><select data-al="${i}" style="max-width:220px">${opts(x.bnm ? mk(x.bnm) : "")}</select>${x.how && x.how !== "같음" ? ` <span class="hint">${x.how}</span>` : ""}</td>`
      + `<td class="n">${nf(x.aq)}</td><td class="n">${nf(x.bq)}</td><td class="n"><b>${x.d == null ? "" : nf(x.d)}</b></td><td>${esc(x.verdict)}</td><td>${x.late.length ? `${x.late.length}건 (최장 ${Math.max(...x.late.map((r) => Math.round((new Date().setHours(0, 0, 0, 0) - r.due) / 86400000)))}일)` : ""}</td></tr>`).join("") + `</table></div>`
    + (o.onlyB.length ? `<h3 style="margin:14px 0 4px;font-size:15px">업체 표에만 있는 품목</h3><table><tr><th>업체 표기</th><th>업체 잔량</th><th>판정</th></tr>${o.onlyB.map((x) => `<tr><td>${esc(x.nm)}</td><td>${nf(x.qty)}</td><td>${x.qty > 0 ? "업체에 미납이 남아 있는데 대아 미납 목록에 없음" : "음수 잔량 (출하가 수주보다 많음)"}</td></tr>`).join("")}</table>` : "")
    + (o.lateRows.length ? `<h3 style="margin:14px 0 4px;font-size:15px">납기 지난 미납 (오래된 순)</h3><div class="gwrap" style="max-height:40vh"><table class="grid"><tr><th>품목명</th><th>발주번호</th><th>수주번호</th><th>발주일자</th><th>납기일자</th><th>발주수량</th><th>미납수량</th><th>지난 일수</th></tr>${o.lateRows.map((r) => `<tr><td>${esc(r.nm)}</td><td>${esc(r.po)}</td><td>${esc(r.so)}</td><td>${dstr(r.od)}</td><td>${dstr(r.due)}</td><td class="n">${nf(r.oq)}</td><td class="n">${nf(r.qty)}</td><td class="n"><b>${r.days}</b></td></tr>`).join("")}</table></div>` : "");
  $("mtDlWrap").style.display = "";
}
function mtWorkbook() {
  const o = MT.out, wb = XLSX.utils.book_new();
  const head = (ws, n) => { for (let c = 0; c < n; c++) { const a = XLSX.utils.encode_cell({ r: 0, c }); if (ws[a]) ws[a].s = { font: { bold: true }, fill: { patternType: "solid", fgColor: { rgb: "D9E1F2" } } }; } };
  const s1 = [["품목명(대아)", "품목코드", "업체 표기", "대아 미납", "업체 잔량", "차이(대아−업체)", "판정", "납기 지난 건수"], ...o.items.map((x) => [x.nm, x.cd, x.bnm, x.aq, x.bq == null ? "" : x.bq, x.d == null ? "" : x.d, x.verdict, x.late.length || ""])];
  const ws1 = XLSX.utils.aoa_to_sheet(s1); ws1["!cols"] = [28, 14, 28, 12, 12, 14, 18, 12].map((w) => ({ wch: w })); head(ws1, 8);
  o.items.forEach((x, i) => { if (x.verdict === "일치") return; for (let c = 0; c < 8; c++) { const a = XLSX.utils.encode_cell({ r: i + 1, c }); if (ws1[a]) ws1[a].s = { fill: { patternType: "solid", fgColor: { rgb: x.bq == null || x.d < 0 ? "FFC7CE" : "FFF2CC" } } }; } });
  XLSX.utils.book_append_sheet(wb, ws1, "품목별 대사");
  const s2 = [["품목명", "품목코드", "발주번호", "수주번호", "발주일자", "납기일자", "발주수량", "미납수량", "발주상태"], ...o.items.flatMap((x) => x.rows.map((r) => [r.nm, r.cd, r.po, r.so, dstr(r.od), dstr(r.due), r.oq == null ? "" : r.oq, r.qty, r.st]))];
  const ws2 = XLSX.utils.aoa_to_sheet(s2); ws2["!cols"] = [28, 14, 16, 18, 12, 12, 10, 10, 10].map((w) => ({ wch: w })); head(ws2, 9); XLSX.utils.book_append_sheet(wb, ws2, "대아 미납 발주건");
  if (o.onlyB.length) { const ws3 = XLSX.utils.aoa_to_sheet([["업체 표기", "업체 잔량"], ...o.onlyB.map((x) => [x.nm, x.qty])]); ws3["!cols"] = [{ wch: 32 }, { wch: 12 }]; head(ws3, 2); XLSX.utils.book_append_sheet(wb, ws3, "업체 표에만 있음"); }
  if (o.lateRows.length) { const ws4 = XLSX.utils.aoa_to_sheet([["품목명", "발주번호", "수주번호", "발주일자", "납기일자", "발주수량", "미납수량", "지난 일수"], ...o.lateRows.map((r) => [r.nm, r.po, r.so, dstr(r.od), dstr(r.due), r.oq == null ? "" : r.oq, r.qty, r.days])]); ws4["!cols"] = [28, 16, 18, 12, 12, 10, 10, 10].map((w) => ({ wch: w })); head(ws4, 8); XLSX.utils.book_append_sheet(wb, ws4, "납기 지난 미납"); }
  return wb;
}

// ---------------------------------------------------------------- 묶기
function initMatch() {
  bindDrop("dropA", "mtA", "mtAName"); bindDrop("dropB", "mtB", "mtBName");
  const again = () => { try { runMatch(); } catch (e) { MT.out = null; } renderMatch(); };
  $("mtA").addEventListener("change", async () => {
    const f = $("mtA").files[0]; if (!f) return;
    try {
      MT.a = parseUnpaid(XLSX.read(await f.arrayBuffer(), { type: "array", cellDates: true }), f.name);
      const vs = uniq(MT.a.rows.map((r) => r.vendor).filter(Boolean));
      $("mtVend").innerHTML = (vs.length !== 1 ? `<option value="">(업체 구분 없이 전부)</option>` : "") + vs.map((v) => `<option>${esc(v)}</option>`).join("");
      $("mtAInfo").textContent = `${MT.a.sheet} 시트 · ${MT.a.rows.length}줄${vs.length ? ` · 업체 ${vs.length}곳` : ""}`;
    } catch (e) { MT.a = null; toast(e.message || String(e)); $("mtAInfo").textContent = ""; }
    again();
  });
  $("mtB").addEventListener("change", async () => {
    const f = $("mtB").files[0]; if (!f) return;
    try { const tables = tablesOf(XLSX.read(await f.arrayBuffer(), { type: "array", cellDates: true })); if (!tables.length) throw new Error("표를 찾지 못했습니다"); MT.bSrc = { tables, ti: 0, cols: guessCols(tables[0]) }; }
    catch (e) { MT.bSrc = null; toast(`${f.name}: ${e.message || e}`); }
    renderBPick(); again();
  });
  $("mtPaste").addEventListener("paste", (e) => { const t = e.clipboardData && e.clipboardData.getData("text/plain"); if (!t) return; e.preventDefault(); const tables = pastedTable(t); MT.bSrc = { tables, ti: 0, cols: guessCols(tables[0]) }; $("mtBName").textContent = "붙여넣은 표"; renderBPick(); again(); });
  $("mtBCols").addEventListener("change", (e) => {
    const s = MT.bSrc, id = e.target.id;
    if (id === "mtBSheet") { s.ti = +e.target.value; s.cols = guessCols(s.tables[s.ti]); }
    if (id === "mtBNm") s.cols.nm = +e.target.value;
    if (id === "mtBQ") s.cols.q = +e.target.value;
    if (id === "mtBH") { const t = s.tables[s.ti]; t.h = Math.max(0, Math.min(t.rows.length - 1, toNum(e.target.value) - 1)); s.cols = guessCols(t); }
    renderBPick(); again();
  });
  $("mtVend").addEventListener("change", again);
  $("mtOut").addEventListener("change", (e) => {
    const i = e.target.dataset.al; if (i == null) return;
    const x = MT.out.items[+i], key = MT.out.vend || "_", al = MT_ALIAS[key] || (MT_ALIAS[key] = {});
    if (e.target.value) al[x.key] = e.target.value; else delete al[x.key];
    store.set(MT_LS, MT_ALIAS); again();
  });
  $("btnMtDl").onclick = () => download(new Blob([XLSX.write(mtWorkbook(), { type: "array", bookType: "xlsx", cellStyles: true })]), `${MT.out.vend || "업체"}_미납_대사_${fmtDate(new Date()).replace(/-/g, "")}.xlsx`);
}
