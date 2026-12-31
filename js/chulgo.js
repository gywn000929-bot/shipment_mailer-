/* 출고 점검: 전산 출고 내역(.xls) × 에어·긴급 품목 → 에어로 나가야 할 품목이 선박 출고일자로 잡혔는지 확인
   (2026-12 실제 사고: 긴급 에어 자재가 선박 일자로 전산 처리되고 실물도 선박으로 나감)
   - 출고 파일: 품목코드·출고일자 머리줄이 있는 시트. 품목은 "거래처 품목코드"(M010-…)로 맞추고 없으면 품목코드.
   - 에어 품목: 주간 리스트·REMAIN·긴급 리스트 엑셀의 에어 시트(Purchase request/Remain > 0),
                어느 시트든 NEED ETD 가 URGENT 이거나 REMARK 에 AIR 가 있는 줄, 붙여 넣은 글의 품목코드.
   - 출고일자별로 에어/선박을 고른다(기본: 줄이 가장 많은 날 = 선박, 나머지 = 에어). */
"use strict";
const CG = { out: [], outFile: "", inb: [], inbFile: "", conf: new Map(), air: new Map(), airFiles: [], mode: {} };
const CODE_RE = /[A-Z]\d{3}-\d{3,7}/gi;
const upk = (s) => clean(s).replace(/\s+/g, "").toUpperCase();
const cdKey = (s) => upk(s).replace(/[^A-Z0-9]/g, "");

function readWb(file) {
  return file.arrayBuffer().then((buf) => XLSX.read(new Uint8Array(buf), { type: "array", cellDates: true }));
}
function headerAt(rows, test) {
  for (let h = 0; h < Math.min(20, rows.length); h++) { const hd = (rows[h] || []).map(upk); if (test(hd)) return [h, hd]; }
  return [-1, null];
}
function dayKey(v) {
  if (v instanceof Date && !isNaN(v)) { const d = dayOf(v); return fmtDate(d); }
  if (typeof v === "number" && v > 30000 && v < 80000) { const d = new Date(Math.round((v - 25569) * 864e5)); return fmtDate(new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate())); }
  const s = clean(v); let m = s.match(/(\d{4})[-./](\d{1,2})[-./](\d{1,2})/);
  if (m) return `${m[1]}-${pad2(+m[2])}-${pad2(+m[3])}`;
  const d = toDate(s); return d ? fmtDate(d) : "";
}
const dayLabel = (k) => { const d = parseISO(k); return `${d.getMonth() + 1}/${d.getDate()}(${weekdayKo(d)})`; };

// ---------------------------------------------------------------- 출고 파일
function readOut(wb) {
  for (const sn of wb.SheetNames) {
    const rows = sheetRows(wb, sn);
    const [h, hd] = headerAt(rows, (hd) => hd.includes("출고일자") && hd.some((c) => c.startsWith("품목코드")));
    if (h < 0) continue;
    const ix = (...names) => { for (const n of names) { const i = hd.indexOf(upk(n)); if (i >= 0) return i; } return -1; };
    const cCust = ix("거래처 품목코드", "거래처품목코드"), cCd = hd.findIndex((c) => c.startsWith("품목코드")), cDt = ix("출고일자"),
      cNm = hd.findIndex((c) => c.startsWith("품목명")), cQ = ix("출고수량"), cU = ix("출고단위"), cP = ix("PALLET No", "PALLETNO"),
      cOrd = ix("고객주문번호", "수주번호"), cTo = ix("출고처명", "매출처명");
    const out = [];
    for (const r of rows.slice(h + 1)) {
      if (!r) continue;
      const cust = cCust >= 0 ? clean(r[cCust]) : "", own = clean(r[cCd]);
      const day = dayKey(r[cDt]); if (!day || !(cust || own)) continue;
      out.push({ key: cdKey(cust || own), cust, own, nm: cNm >= 0 ? clean(r[cNm]) : "", day, qty: toNum(r[cQ]), unit: cU >= 0 ? clean(r[cU]) : "",
        plt: cP >= 0 ? clean(r[cP]) : "", ord: cOrd >= 0 ? clean(r[cOrd]) : "", to: cTo >= 0 ? clean(r[cTo]) : "" });
    }
    if (out.length) return out;
  }
  return null;
}

// ---------------------------------------------------------------- 입고 파일 (전산 입고 내역: 입고일자 · 수주처 품목코드)
function readInb(wb) {
  for (const sn of wb.SheetNames) {
    const rows = sheetRows(wb, sn);
    const [h, hd] = headerAt(rows, (hd) => hd.includes("입고일자") && hd.some((c) => c.startsWith("품목코드")));
    if (h < 0) continue;
    const ix = (...names) => { for (const n of names) { const i = hd.indexOf(upk(n)); if (i >= 0) return i; } return -1; };
    const cCust = ix("수주처 품목코드", "수주처품목코드"), cCd = hd.findIndex((c) => c.startsWith("품목코드")), cDt = ix("입고일자"),
      cNm = ix("품목명"), cQ = ix("입고수량"), cU = ix("단위"), cOrd = ix("수주번호"), cV = ix("거래처명");
    const out = [];
    for (const r of rows.slice(h + 1)) {
      if (!r) continue;
      const cust = cCust >= 0 ? clean(r[cCust]) : "", own = clean(r[cCd]);
      const day = dayKey(r[cDt]); if (!day || !(cust || own)) continue;
      out.push({ key: cdKey(cust || own), own, nm: cNm >= 0 ? clean(r[cNm]) : "", day, qty: toNum(r[cQ]), unit: cU >= 0 ? clean(r[cU]) : "",
        ord: cOrd >= 0 ? clean(r[cOrd]) : "", vend: cV >= 0 ? clean(r[cV]) : "" });
    }
    if (out.length) return out;
  }
  return null;
}

// ---------------------------------------------------------------- 에어·긴급 목록
function addAir(code, info) {
  const k = cdKey(code); if (!k) return;
  if (!CG.air.has(k)) CG.air.set(k, { cd: upk(code), nm: "", qty: 0, why: new Set(), remark: new Set(), need: "" });
  const it = CG.air.get(k);
  if (info.nm && !it.nm) it.nm = info.nm;
  if (info.qty) it.qty += info.qty;
  if (info.why) it.why.add(info.why);
  if (info.remark) it.remark.add(info.remark);
  if (info.need && !it.need) it.need = info.need;
}
// ---------------------------------------------------------------- 컨펌 (공장 에어 컨펌 표의 CONFIRM 칸: "10-Dec", "15-DEC, THE Q'TY IS NOT FIXED YET", "CHECKING" …)
function confDate(v) {
  if (v instanceof Date && !isNaN(v)) return fmtDate(dayOf(v));
  if (typeof v === "number" && v > 30000 && v < 80000) return dayKey(v);
  const m = clean(v).match(/(\d{1,2})[-\s./]?(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[A-Z]*(?:[-\s./,]+(\d{2,4}))?/i);
  if (!m) { const k = clean(v).match(/^(\d{4})[-./](\d{1,2})[-./](\d{1,2})/); return k ? dayKey(clean(v)) : ""; }
  const mi = MON.findIndex((x) => x.toLowerCase() === m[2].slice(0, 3).toLowerCase()), now = new Date();
  let y = m[3] ? (m[3].length === 2 ? 2000 + +m[3] : +m[3]) : now.getFullYear();
  if (!m[3]) { const d = new Date(y, mi, +m[1]); if (d - now > 183 * 864e5) y--; else if (now - d > 183 * 864e5) y++; }
  return fmtDate(new Date(y, mi, +m[1]));
}
function addConf(cd, o) {
  const raw = clean(o.raw); if (!raw) return;
  const k = cdKey(cd), date = confDate(o.raw);
  if (CG.conf.has(k) && !date) return;
  CG.conf.set(k, { cd: upk(cd), nm: o.nm || "", maker: o.maker || "", raw, date, need: o.need || "", remain: o.remain || 0, rm: o.rm || "",
    unsure: /NOT\s*(FIXED|CONFIRM)|CHECK|TBD|\?/i.test(raw) });
}
function readAirWb(wb, fname) {
  let n = 0;
  for (const sn of wb.SheetNames) {
    const rows = sheetRows(wb, sn);
    const [h, hd] = headerAt(rows, (hd) => hd.includes("ITEMCD"));
    if (h < 0) continue;
    const ix = (...names) => { for (const nm of names) { const i = hd.indexOf(upk(nm)); if (i >= 0) return i; } return -1; };
    const cCd = hd.indexOf("ITEMCD"), cNm = ix("Part Name", "ITEM NM", "ITEMNM"), cPr = ix("Purchase request"), cRem = ix("Remain"),
      cNeed = ix("NEED ETD"), cRm = ix("REMARK"), cCf = ix("CONFIRM"), cMk = ix("Maker");
    const airSheet = /air|에어/i.test(sn) || cPr >= 0 || cRem >= 0;
    for (const r of rows.slice(h + 1)) {
      if (!r) continue;
      const cd = clean(r[cCd]); if (!/^[A-Z]\d{3}-?\d{3,7}/i.test(cd)) continue;
      const need = cNeed >= 0 ? clean(r[cNeed]) : "", rm = cRm >= 0 ? clean(r[cRm]) : "";
      const q = cRem >= 0 ? toNum(r[cRem]) : cPr >= 0 ? toNum(r[cPr]) : 0;
      const urgent = /URGENT/i.test(need), byAir = /\bAIR\b/i.test(rm);
      if (cCf >= 0) addConf(cd, { raw: r[cCf], nm: cNm >= 0 ? clean(r[cNm]) : "", maker: cMk >= 0 ? clean(r[cMk]) : "", need, remain: cRem >= 0 ? toNum(r[cRem]) : 0, rm });
      if ((airSheet && q > 0) || urgent || byAir) {
        addAir(cd, { nm: cNm >= 0 ? clean(r[cNm]) : "", qty: airSheet ? q : 0, why: urgent ? "URGENT" : airSheet ? "에어" : "REMARK AIR", remark: rm, need });
        n++;
      }
    }
  }
  CG.airFiles.push(`${fname} (${n}줄)`);
  return n;
}
function readAirPaste() {
  const t = $("cgPaste").value || ""; let n = 0;
  // 표를 복사해 붙인 경우(탭으로 나뉜 칸): 머리줄의 CONFIRM 칸, 없으면 Item cd 기준 위치(Maker·Part Name·Remain·STOCK·CONFIRM·Short Del.·NEED ETD·REMARK)
  let hd = null;
  for (const line of t.split(/\r?\n/)) {
    const cells = line.split("\t").map((x) => x.trim());
    if (cells.length >= 4 && cells.some((c) => /^CONFIRM$/i.test(c))) { hd = cells.map(upk); continue; }
    const ci = cells.findIndex((c) => /^[A-Z]\d{3}-\d{3,7}/i.test(c)); if (ci < 0 || cells.length < ci + 6) continue;
    const at = (name, off) => { if (hd) { const i = hd.indexOf(upk(name)); return i >= 0 ? cells[i] || "" : ""; } return cells[ci + off] || ""; };
    addConf(cells[ci], { raw: at("CONFIRM", 5), nm: at("Part Name", 2), maker: at("Maker", 1), need: at("NEED ETD", 7), remain: toNum(at("Remain", 3)), rm: at("REMARK", 8) });
  }
  for (const line of t.split(/\r?\n/)) {
    const codes = line.match(CODE_RE); if (!codes) continue;
    const one = line.replace(/\s+/g, " ").trim(), u = one.toUpperCase().lastIndexOf("URGENT");
    const rm = /\bAIR\b|shipped|sea/i.test(one) ? (u >= 0 ? one.slice(u + 6).trim() : one).slice(0, 140) : "";
    for (const c of uniq(codes)) { addAir(c, { why: /URGENT/i.test(line) ? "URGENT" : "붙여 넣음", remark: rm }); n++; }
  }
  return n;
}

// ---------------------------------------------------------------- 날짜별 에어/선박
function defaultModes() {
  const cnt = {}; CG.out.forEach((r) => { cnt[r.day] = (cnt[r.day] || 0) + 1; });
  const days = Object.keys(cnt).sort(); const sea = days.slice().sort((a, b) => cnt[b] - cnt[a])[0];
  CG.mode = {}; days.forEach((d) => { CG.mode[d] = d === sea ? "sea" : "air"; });
  return cnt;
}
function renderDays() {
  const cnt = {}, plt = {}; CG.out.forEach((r) => { cnt[r.day] = (cnt[r.day] || 0) + 1; if (r.plt) (plt[r.day] = plt[r.day] || new Set()).add(r.plt); });
  const days = Object.keys(CG.mode).sort();
  $("cgDays").innerHTML = days.map((d) => {
    const p = plt[d] ? [...plt[d]] : [], pt = p.length ? `파렛트 ${p.length > 4 ? p.slice(0, 4).join(" · ") + " …" : p.join(" · ")}` : "파렛트 없음";
    return `<div class="dayRow"><b>${dayLabel(d)}</b><span class="hint">${cnt[d]}줄 · ${esc(pt)}</span><span class="sp"></span>
      <button class="sm md ${CG.mode[d] === "air" ? "air on" : ""}" data-d="${d}" data-m="air">✈ 에어</button><button class="sm md ${CG.mode[d] === "sea" ? "sea on" : ""}" data-d="${d}" data-m="sea">🚢 선박</button></div>`;
  }).join("");
}

// ---------------------------------------------------------------- 점검
function check() {
  const by = new Map(); CG.out.forEach((r) => { if (!by.has(r.key)) by.set(r.key, []); by.get(r.key).push(r); });
  const ib = new Map(); CG.inb.forEach((r) => { if (!ib.has(r.key)) ib.set(r.key, []); ib.get(r.key).push(r); });
  const hasOut = CG.out.length > 0, res = [];
  for (const [k, it] of CG.air) {
    const rows = (by.get(k) || []).slice().sort((a, b) => a.day.localeCompare(b.day));
    const air = rows.filter((r) => CG.mode[r.day] === "air"), sea = rows.filter((r) => CG.mode[r.day] === "sea");
    const ins = (ib.get(k) || []).slice().sort((a, b) => a.day.localeCompare(b.day));
    const st = rows.length ? (!air.length ? "sea" : sea.length ? "mix" : "air") : hasOut ? (ins.length ? "inOnly" : "none") : ins.length ? "in" : "noIn";
    res.push({ it, rows, ins, st, nm: it.nm || (rows[0] && rows[0].nm) || (ins[0] && ins[0].nm) || "" });
  }
  const ord = { sea: 0, inOnly: 1, in: 2, noIn: 3, mix: 4, air: 5, none: 6 };
  return res.sort((a, b) => ord[a.st] - ord[b.st] || a.it.cd.localeCompare(b.it.cd));
}
function confCut() {
  const v = $("cgCut") && $("cgCut").value; if (v) return v;
  const ds = (CG.out.length ? CG.out : CG.inb).map((r) => r.day).sort();
  return ds.length ? ds[ds.length - 1] : fmtDate(new Date());
}
function confCheck() {   // 컨펌 날짜가 기준일 이전인데 입고(또는 출고) 내역이 없는 자재
  const hasIn = CG.inb.length > 0, hasOut = CG.out.length > 0; if (!CG.conf.size || !(hasIn || hasOut)) return [];
  const inK = new Set(CG.inb.map((r) => r.key)), outK = new Set(CG.out.map((r) => r.key)), cut = confCut(), res = [];
  for (const [k, c] of CG.conf) {
    if (!c.date || c.date > cut) continue;
    const noIn = hasIn && !inK.has(k), noOut = hasOut && !outK.has(k);
    if (noIn || noOut) res.push(Object.assign({ key: k, noIn, noOut }, c));
  }
  return res.sort((a, b) => a.date.localeCompare(b.date) || a.cd.localeCompare(b.cd));
}
const confState = (c) => [c.noIn ? "미입고" : CG.inb.length ? "입고됨" : "", c.noOut ? "미출고" : CG.out.length ? "출고됨" : ""].filter(Boolean).join(" · ");
const ST = { sea: ["🚨 선박으로만 출고", "bad"], mix: ["✅ 에어·선박 나눠 출고 (정상)", "good"], air: ["✅ 에어로 출고", "good"], none: ["출고 내역 없음", "nil"],
  inOnly: ["📥 입고됨 · 출고 안 됨", "info"], in: ["📥 입고됨 → 에어 날짜로 출고", "info"], noIn: ["입고 안 됨", "nil"] };
// 입고·출고 수량 대조 — 입고 파일의 품목별 합계와 출고 파일의 품목별 합계 비교 (에어 품목과 상관없이 전체)
const QST = { qMore: ["⚠ 입고보다 많이 출고", "bad"], qUnit: ["단위 다름 — 확인", "mid"], qLess: ["입고보다 적게 출고", "mid"], qNo: ["입고됨 · 출고 안 됨", "info"] };
const qSum = (q) => Object.entries(q).map(([u, v]) => `${fmtNum(v) || 0}${u ? " " + u : ""}`).join(" + ") || "0";
/** 입고가 여러 번인 품목에서 마지막 입고일 수량(단위별 합)이 출고 합계와 같은가. 한 달치 입고를 넣으면 이미 나간 물량까지 더해지기 때문 */
function lastInSame(rows, outQ) {
  const last = rows.map((o) => o.day).sort().pop(), q = {}; if (!last) return false;
  for (const o of rows) if (o.day === last) q[o.unit || ""] = (q[o.unit || ""] || 0) + (o.qty || 0);
  return [...new Set([...Object.keys(q), ...Object.keys(outQ)])].every((u) => Math.abs((q[u] || 0) - (outQ[u] || 0)) < 0.0005);
}
function qtyCheck() {
  if (!CG.out.length || !CG.inb.length) return null;
  const group = (a) => { const m = new Map(); for (const o of a) { let x = m.get(o.key); if (!x) m.set(o.key, (x = { q: {}, rows: [] })); const u = o.unit || ""; x.q[u] = (x.q[u] || 0) + (o.qty || 0); x.rows.push(o); } return m; };
  const I = group(CG.inb), O = group(CG.out), res = [], c = { eq: 0, eqLast: 0, qMore: 0, qUnit: 0, qLess: 0, qNo: 0, onlyOut: 0 }, onlyOut = [], lastSame = [];
  for (const [k, x] of I) {
    const y = O.get(k); let st, diff = "";
    if (!y) st = "qNo";
    else {
      const ui = Object.keys(x.q).sort().join(), uo = Object.keys(y.q).sort().join();
      if (ui !== uo) st = "qUnit";
      else {
        const d = Object.keys(x.q).map((u) => [u, Math.round(((y.q[u] || 0) - x.q[u]) * 1000) / 1000]).filter(([, v]) => v);
        if (!d.length) { c.eq++; continue; }
        st = d.some(([, v]) => v > 0) ? "qMore" : "qLess";
        if (st === "qLess" && lastInSame(x.rows, y.q)) {   // 사용자 결정(2026-12-31): 맞음으로 본다
          c.eqLast++; lastSame.push({ cd: y.rows[0].cust || x.rows[0].cust || x.rows[0].own, nm: x.rows[0].nm || y.rows[0].nm || "", inQ: qSum(x.q), outQ: qSum(y.q), day: dayLabel(x.rows.map((o) => o.day).sort().pop()) }); continue;
        }
        diff = d.map(([u, v]) => `${v > 0 ? "+" : "−"}${fmtNum(Math.abs(v))}${u ? " " + u : ""}`).join(", ");
      }
    }
    c[st]++;
    const r0 = x.rows[0], o0 = y && y.rows[0];
    res.push({ st, key: k, cd: (o0 && o0.cust) || r0.cust || r0.own, own: r0.own, nm: r0.nm || (o0 && o0.nm) || "", vend: uniq(x.rows.map((o) => o.vend).filter(Boolean)).join(", "),
      inQ: qSum(x.q), outQ: y ? qSum(y.q) : "0", diff: diff || (st === "qNo" ? `−${qSum(x.q)}` : "단위 확인"),
      ins: x.rows.slice().sort((a, b) => a.day.localeCompare(b.day)), outs: y ? y.rows.slice().sort((a, b) => a.day.localeCompare(b.day)) : [] });
  }
  for (const [k, y] of O) if (!I.has(k)) { c.onlyOut++; onlyOut.push({ cd: y.rows[0].cust || y.rows[0].own, nm: y.rows[0].nm, outQ: qSum(y.q) }); }
  const ord = { qMore: 0, qUnit: 1, qLess: 2, qNo: 3 };
  res.sort((a, b) => ord[a.st] - ord[b.st] || a.cd.localeCompare(b.cd));
  const span = (a) => { const d = a.map((r) => r.day).sort(); return d.length ? (d[0] === d[d.length - 1] ? dayLabel(d[0]) : `${dayLabel(d[0])} ~ ${dayLabel(d[d.length - 1])}`) : ""; };
  return { res, c, onlyOut, lastSame, inSpan: span(CG.inb), outSpan: span(CG.out), items: I.size };
}
const qInLine = (o) => `${dayLabel(o.day)} ${fmtNum(o.qty) || 0}${o.unit ? " " + o.unit : ""}${o.ord ? " / " + o.ord : ""}`;
const qOutLine = (o) => `${CG.mode[o.day] === "sea" ? "선박" : CG.mode[o.day] === "air" ? "에어" : ""} ${dayLabel(o.day)} ${fmtNum(o.qty) || 0}${o.unit ? " " + o.unit : ""}${o.plt ? " / PLT " + o.plt : ""}`.trim();
function qtyHtml(Q) {
  const n = Q.res.length, c = Q.c;
  const head = `<h3 class="cfH">📦 입고·출고 수량 대조 <span class="${n ? "cfBad" : "cfOk"}">${n}건</span>
    <span class="hint">입고 ${Q.items}품목 중 수량 같음 ${c.eq + c.eqLast}${c.eqLast ? ` (마지막 입고분 기준 ${c.eqLast} 포함)` : ""} · 많이 출고 ${c.qMore} · 단위 다름 ${c.qUnit} · 적게 출고 ${c.qLess} · 출고 안 됨 ${c.qNo}</span></h3>
    <div class="hint">입고 파일 ${Q.inSpan} / 출고 파일 ${Q.outSpan} 기준 — 두 파일의 날짜 범위가 다르면 다음 주에 나갈 물량이 '출고 안 됨'으로 보일 수 있어요.</div>`;
  const body = n ? `<div class="tw"><table class="cgTbl"><thead><tr><th>상태</th><th>ITEM CD</th><th>품명</th><th>입고 (${esc(Q.inSpan)})</th><th>출고 (${esc(Q.outSpan)})</th><th>차이</th></tr></thead><tbody>${Q.res.map((r) =>
    `<tr class="${QST[r.st][1]}"><td class="st">${QST[r.st][0]}</td><td><b>${esc(r.cd)}</b>${r.own && r.own !== r.cd ? `<div class="hint">${esc(r.own)}</div>` : ""}</td><td>${esc(r.nm)}${r.vend ? `<div class="hint">${esc(r.vend)}</div>` : ""}</td>
     <td><b>${esc(r.inQ)}</b>${r.ins.map((o) => `<div class="o">📥 ${esc(qInLine(o))}</div>`).join("")}</td>
     <td><b>${esc(r.outQ)}</b>${r.outs.map((o) => `<div class="o ${CG.mode[o.day] || ""}">${esc(qOutLine(o))}</div>`).join("") || `<div class="hint">출고 내역 없음</div>`}</td>
     <td><b>${esc(r.diff)}</b></td></tr>`).join("")}</tbody></table></div>`
    : `<div class="sumOk">✅ 입고된 품목은 모두 입고 수량 그대로 출고됐습니다.</div>`;
  const only = Q.onlyOut.length ? `<details class="hint" style="margin-top:6px"><summary>입고 파일에 없는데 출고된 품목 ${Q.onlyOut.length}건 (이전 재고일 수 있음)</summary>${Q.onlyOut.map((o) => `<div>${esc(o.cd)} · ${esc(o.nm)} · ${esc(o.outQ)}</div>`).join("")}</details>` : "";
  const last = Q.lastSame.length ? `<details class="hint" style="margin-top:6px"><summary>마지막 입고분이 출고 수량과 같아 맞음으로 본 품목 ${Q.lastSame.length}건</summary>${Q.lastSame.map((o) => `<div>${esc(o.cd)} · ${esc(o.nm)} · ${esc(o.day)} 입고분 = 출고 ${esc(o.outQ)} (입고 합계 ${esc(o.inQ)})</div>`).join("")}</details>` : "";
  return head + body + last + only;
}
const inTxt = (r) => r.ins.map((o) => `${dayLabel(o.day)} ${fmtNum(o.qty) || 0}${o.unit ? " " + o.unit : ""}${o.ord ? " / " + o.ord : ""}`);
function render() {
  const box = $("cgResult");
  const hasOut = CG.out.length > 0, hasIn = CG.inb.length > 0;
  const Q = qtyCheck(); CG.lastQty = Q;
  if (!(hasOut || hasIn) || (!CG.air.size && !Q)) {
    $("cgDays").innerHTML = "";
    box.innerHTML = `<div class="hint">${!(hasOut || hasIn) ? "① 출고 또는 입고 파일을 넣어 주세요." : ""} ${!CG.air.size ? "② 에어·긴급 품목(리스트 엑셀 또는 붙여 넣기)을 넣어 주세요. (입고·출고 파일을 둘 다 넣으면 수량 대조는 바로 됩니다)" : ""}</div>`;
    $("btnCgCopy").disabled = $("btnCgXlsx").disabled = $("btnCgDoc").disabled = true; return;
  }
  if (hasOut) renderDays(); else $("cgDays").innerHTML = `<div class="hint">출고 파일이 없어 <b>입고 기준</b>으로 봅니다. 입고된 에어·긴급 품목은 <b>에어 출고일</b>로 잡으세요. 출고를 잡은 뒤 출고 파일을 넣으면 에어/선박까지 확인합니다.</div>`;
  const res = check(), c = { sea: 0, mix: 0, air: 0, none: 0, inOnly: 0, in: 0, noIn: 0 }; res.forEach((r) => c[r.st]++);
  const showNone = $("cgShowNone").checked;
  const sum = !hasOut
    ? `<div class="sumIn">📥 입고 기준: 에어·긴급 품목 ${res.length}건 중 <b>${c.in}건 입고됨</b> → 전산 출고를 잡을 때 <b>에어 출고일</b>로 잡으세요. 입고 안 된 품목 ${c.noIn}건은 업체에 확인하세요.</div>`
    : c.sea
    ? `<div class="sumBad">🚨 에어로 나가야 할 품목 중 <b>${c.sea}건이 선박 출고일자로만</b> 잡혀 있습니다. 전산 출고일자와 실물(파렛트)을 바로 확인하세요.</div>`
    : `<div class="sumOk">✅ 에어·긴급 품목 중 선박 출고일자로 잡힌 것은 없습니다.</div>`;
  const counts = hasOut ? `<div class="hint">에어·긴급 품목 ${res.length}건 — 🚨 ${c.sea} · ✅ ${c.air + c.mix} (나눠 출고 ${c.mix} 포함)${hasIn ? ` · 입고됨·출고 안 됨 ${c.inOnly}` : ""} · 출고 없음 ${c.none}</div>`
    : `<div class="hint">에어·긴급 품목 ${res.length}건 — 📥 입고됨 ${c.in} · 입고 안 됨 ${c.noIn}</div>`;
  const rowsHtml = res.filter((r) => showNone || !["none", "noIn"].includes(r.st)).map((r) => {
    const [lab, cls] = ST[r.st];
    const outs = r.rows.map((o) => `<div class="o ${CG.mode[o.day]}">${CG.mode[o.day] === "sea" ? "🚢" : "✈"} ${dayLabel(o.day)} · ${fmtNum(o.qty) || 0}${esc(o.unit ? " " + o.unit : "")}${o.plt ? " · PLT " + esc(o.plt) : ""}${o.ord ? ` <span class="hint">${esc(o.ord)}</span>` : ""}</div>`).join("") || `<span class="hint">이 출고 파일에 없음</span>`;
    const why = [...r.it.why].join(", ") + (r.it.qty ? ` · 에어 ${fmtNum(r.it.qty)}` : "") + (r.it.need ? ` · NEED ETD ${esc(r.it.need)}` : "");
    const rm = [...r.it.remark].map((x) => `<div class="rm">${esc(x)}</div>`).join("");
    const own = (r.rows[0] && r.rows[0].own) || (r.ins[0] && r.ins[0].own) || "";
    const ins = hasIn ? `<td>${inTxt(r).map((x) => `<div class="o">📥 ${esc(x)}</div>`).join("") || `<span class="hint">이 입고 파일에 없음</span>`}</td>` : "";
    return `<tr class="${cls}"><td class="st">${lab}</td><td><b>${esc(r.it.cd)}</b>${own ? `<div class="hint">${esc(own)}</div>` : ""}</td><td>${esc(r.nm)}</td><td>${why}${rm}</td>${ins}${hasOut ? `<td>${outs}</td>` : ""}</tr>`;
  }).join("");
  box.innerHTML = !CG.air.size ? `<div class="hint">에어·긴급 품목을 넣지 않아 에어/선박 점검은 건너뜁니다.</div>` : sum + counts + `<div class="tw"><table class="cgTbl"><thead><tr><th>상태</th><th>ITEM CD</th><th>품명</th><th>에어 근거</th>${hasIn ? "<th>입고 내역 (입고일자 · 수량 · 수주번호)</th>" : ""}${hasOut ? "<th>출고 내역 (출고일자 · 수량 · 파렛트 · 주문번호)</th>" : ""}</tr></thead><tbody>${rowsHtml}</tbody></table></div>`;
  if (Q) box.innerHTML += qtyHtml(Q);
  const cf = confCheck(); CG.lastConf = cf;
  if (CG.conf.size) {
    const datedN = [...CG.conf.values()].filter((c) => c.date).length;
    box.innerHTML += `<h3 class="cfH">📋 컨펌 날짜가 있는데 ${CG.out.length ? "입고·출고" : "입고"} 안 된 자재 <span class="${cf.length ? "cfBad" : "cfOk"}">${cf.length}건</span>
      <span class="hint">컨펌 표 ${CG.conf.size}품목 중 날짜 있는 것 ${datedN} · 기준일 ${dayLabel(confCut())} 까지</span></h3>` + (cf.length
      ? `<div class="tw"><table class="cgTbl"><thead><tr><th>상태</th><th>컨펌</th><th>ITEM CD</th><th>품명</th><th>Maker</th><th>Remain</th><th>NEED ETD</th><th>REMARK</th></tr></thead><tbody>${cf.map((c) =>
        `<tr class="${c.noIn ? "bad" : "mid"}"><td class="st">${esc(confState(c))}</td><td><b>${esc(dayLabel(c.date))}</b>${c.unsure ? '<div class="rm">수량·일정 미확정</div>' : ""}<div class="rm">${esc(c.raw)}</div></td><td><b>${esc(c.cd)}</b></td><td>${esc(c.nm)}</td><td>${esc(c.maker)}</td><td>${fmtNum(c.remain)}</td><td>${esc(c.need)}</td><td>${esc(c.rm)}</td></tr>`).join("")}</tbody></table></div>`
      : `<div class="sumOk">✅ 기준일까지 컨펌된 자재는 모두 ${CG.out.length ? "입고·출고" : "입고"}됐습니다.</div>`);
  }
  $("btnCgCopy").disabled = $("btnCgXlsx").disabled = $("btnCgDoc").disabled = false;
  CG.last = res;
}
function confLines() {
  const cf = CG.lastConf || []; if (!cf.length) return [];
  return ["", `[컨펌 날짜가 있는데 ${CG.out.length ? "입고·출고" : "입고"} 안 된 자재] ${cf.length}건`, ...cf.map((c) => `${confState(c)}\t컨펌 ${dayLabel(c.date)}\t${c.cd}\t${c.nm}\t${c.maker}`)];
}
function qtyLines() {
  const Q = CG.lastQty; if (!Q || !Q.res.length) return [];
  return ["", `[입고·출고 수량 대조] ${Q.res.length}건 (입고 ${Q.inSpan} / 출고 ${Q.outSpan})`, ...Q.res.map((r) => `${QST[r.st][0].replace("⚠ ", "")}\t${r.cd}\t${r.nm}\t입고 ${r.inQ}\t출고 ${r.outQ}\t차이 ${r.diff}`)];
}
function copyText() {
  if (!CG.out.length) {
    const res = (CG.last || []).filter((r) => r.st === "in");
    const t = [`[출고 점검 · 입고 기준] 입고된 에어·긴급 품목 ${res.length}건 → 에어 출고일로 출고`, ...res.map((r) => `${r.it.cd}\t${r.nm}\t입고 ${inTxt(r).join(" / ")}`), ...confLines(), ...qtyLines()].join("\n");
    return (navigator.clipboard ? navigator.clipboard.writeText(t) : Promise.reject()).then(() => toast("복사했습니다."), () => { prompt("아래 내용을 복사하세요", t); });
  }
  const res = (CG.last || []).filter((r) => r.st === "sea");
  const lines = CG.air.size ? [`[출고 점검] 에어·긴급 품목 중 선박 출고일자로 잡힌 품목 ${res.length}건`] : [];
  for (const r of res) lines.push(`${r.it.cd}\t${r.nm}\t` + r.rows.map((o) => `${CG.mode[o.day] === "sea" ? "선박" : "에어"} ${dayLabel(o.day)} ${fmtNum(o.qty) || 0}${o.plt ? " PLT " + o.plt : ""}`).join(" / "));
  const t = lines.concat(confLines(), qtyLines()).join("\n");
  (navigator.clipboard ? navigator.clipboard.writeText(t) : Promise.reject()).then(() => toast("복사했습니다. 메일·메신저에 붙여 넣으세요."), () => { prompt("아래 내용을 복사하세요", t); });
}

// ---------------------------------------------------------------- 파일 넣기
async function onOutFiles(files) {
  for (const f of files) {
    try {
      const wb = await readWb(f), rows = readOut(wb);
      if (rows) { CG.out = rows; CG.outFile = f.name; defaultModes(); }
      else { const ins = readInb(wb); if (!ins) { toast(`${f.name}: 출고 내역(출고일자)·입고 내역(입고일자) 표를 못 찾았습니다.`); continue; } CG.inb = ins; CG.inbFile = f.name; }
    } catch (e) { toast(`${f.name}: 읽기 오류 — ${e.message}`); }
  }
  const parts = []; if (CG.out.length) parts.push(`출고: ${CG.outFile} — ${CG.out.length}줄`); if (CG.inb.length) parts.push(`입고: ${CG.inbFile} — ${CG.inb.length}줄`);
  $("cgOutName").textContent = parts.length ? parts.join(" / ") : "아직 없음"; $("dropOut").classList.toggle("has", parts.length > 0);
  render();
}
function wireDrop(zoneId, inputId, fn) {
  const z = $(zoneId), i = $(inputId);
  z.addEventListener("click", () => i.click());
  z.addEventListener("dragover", (e) => { e.preventDefault(); z.classList.add("over"); });
  z.addEventListener("dragleave", () => z.classList.remove("over"));
  z.addEventListener("drop", (e) => { e.preventDefault(); z.classList.remove("over"); fn([...e.dataTransfer.files]); });
  i.addEventListener("change", () => { fn([...i.files]); i.value = ""; });
}
function rebuildAir() {
  CG.air = new Map(); CG.airFiles = []; CG.conf = new Map();
  for (const [wb, name] of CG.airWbs || []) readAirWb(wb, name);
}
function initChulgo() {
  wireDrop("dropOut", "cgOut", onOutFiles);
  wireDrop("dropAir", "cgAir", async (files) => {
    CG.airWbs = CG.airWbs || [];
    for (const f of files) { try { const wb = await readWb(f); if (readOut(wb) || readInb(wb)) { await onOutFiles([f]); continue; } CG.airWbs.push([wb, f.name]); } catch (e) { toast(`${f.name}: 읽기 오류 — ${e.message}`); } }
    applyAir();
  });
  $("cgPaste").addEventListener("input", applyAir);
  $("cgDays").addEventListener("click", (e) => { const b = e.target.closest("button[data-d]"); if (!b) return; CG.mode[b.dataset.d] = b.dataset.m; render(); });
  $("cgShowNone").addEventListener("change", render);
  $("cgCut").addEventListener("change", render);
  $("btnCgCopy").addEventListener("click", copyText);
  $("btnCgXlsx").addEventListener("click", downloadXlsx);
  $("btnCgDoc").addEventListener("click", downloadDoc);
  $("btnCgClear").addEventListener("click", () => { CG.out = []; CG.inb = []; CG.mode = {}; CG.airWbs = []; $("cgPaste").value = ""; $("cgOutName").textContent = "아직 없음"; $("dropOut").classList.remove("has"); $("cgDays").innerHTML = ""; applyAir(); });
  // 다른 곳(엑셀·메일)에서 표를 복사해 화면에 Ctrl+V 하면 붙여 넣기 칸으로
  document.addEventListener("paste", (e) => { if (e.target === $("cgPaste")) return; const t = e.clipboardData && e.clipboardData.getData("text"); if (!t || !CODE_RE.test(t)) return; CODE_RE.lastIndex = 0; $("cgPaste").value += (($("cgPaste").value && "\n") || "") + t; applyAir(); });
  render();
}
function applyAir() {
  rebuildAir();
  const n = readAirPaste();
  const parts = CG.airFiles.slice(); if (n) parts.push(`붙여 넣은 품목코드 ${n}개`);
  $("cgAirName").textContent = parts.length ? parts.join(", ") : "아직 없음"; $("dropAir").classList.toggle("has", parts.length > 0);
  render();
}

// ---------------------------------------------------------------- 보고서 받기 (엑셀 · Word)
// 보고서에는 조치가 필요한 품목만 넣는다. 에어·선박 나눠 출고, 에어로 출고는 정상이라 건수만 적는다.
function reportData() {
  const hasAir = CG.air.size > 0, all = hasAir ? CG.last || [] : [], hasOut = CG.out.length > 0, hasIn = CG.inb.length > 0, Q = CG.lastQty;
  const c = { sea: 0, mix: 0, air: 0, none: 0, inOnly: 0, in: 0, noIn: 0 }; all.forEach((r) => c[r.st]++);
  const now = new Date(), cnt = {}; CG.out.forEach((r) => { cnt[r.day] = (cnt[r.day] || 0) + 1; });
  const outTxt = (r) => r.rows.map((o) => `${CG.mode[o.day] === "sea" ? "선박" : "에어"} ${dayLabel(o.day)} ${fmtNum(o.qty) || 0}${o.unit ? " " + o.unit : ""}${o.plt ? " / PLT " + o.plt : ""}${o.ord ? " / " + o.ord : ""}`).join("\n") || "-";
  const ordTxt = (r) => uniq([...r.rows, ...r.ins].map((o) => o.ord).filter(Boolean)).join("\n");
  const reqTxt = (r) => [[...r.it.why].filter((w) => w !== "붙여 넣음").join(", "), r.it.qty ? `에어 ${fmtNum(r.it.qty)}` : "", r.it.need && !/URGENT/i.test(r.it.need) ? `NEED ${r.it.need}` : ""].filter(Boolean).join(" · ") || "긴급";
  const row = (r) => ({ st: r.st, cd: r.it.cd, own: (r.rows[0] && r.rows[0].own) || (r.ins[0] && r.ins[0].own) || "", nm: r.nm, req: reqTxt(r),
    rm: [...r.it.remark].join(" / "), inb: r.ins.map((o) => `${dayLabel(o.day)} ${fmtNum(o.qty) || 0}${o.unit ? " " + o.unit : ""}${o.ord ? " / " + o.ord : ""}`).join("\n") || "-", out: outTxt(r), ord: ordTxt(r) });
  const groups = (hasOut
    ? [["sea", "선박 출고일자로 잡힌 에어·긴급 품목", "전산 출고일자를 에어 날짜로 고치고, 실물이 선박 파렛트에 실렸는지 확인"],
       ...(hasIn ? [["inOnly", "입고됐지만 출고가 안 잡힌 에어·긴급 품목", "에어 출고일로 출고 처리"]] : [])]
    : [["in", "입고된 에어·긴급 품목", "전산 출고를 잡을 때 에어 출고일로 처리"], ["noIn", "입고 안 된 에어·긴급 품목", "업체에 입고 일정 확인"]])
    .map(([st, title, todo]) => ({ st, title, todo, rows: all.filter((r) => r.st === st).map(row) }));
  const qRows = Q ? [["입고·출고 수량 같음", Q.c.eq + Q.c.eqLast], ["입고보다 많이 출고 · 단위 다름 (조치 필요)", Q.c.qMore + Q.c.qUnit], ["입고보다 적게 출고 · 출고 안 됨 (확인 필요)", Q.c.qLess + Q.c.qNo]] : [];
  const airRows = hasOut
    ? [["에어·긴급 품목", all.length], ["선박 출고일자로 잡힘 (조치 필요)", c.sea], ...(hasIn && c.inOnly ? [["입고됨 · 출고 안 됨 (조치 필요)", c.inOnly]] : []), ["에어로 출고 (정상, 에어·선박 나눔 포함)", c.air + c.mix], ["출고 내역 없음", c.none]]
    : [["에어·긴급 품목", all.length], ["입고됨 → 에어 출고일로 출고", c.in], ["입고 안 됨", c.noIn]];
  const sumRows = [...(hasAir ? airRows : []), ...qRows];
  const need = hasOut ? c.sea + (hasIn ? c.inOnly : 0) : c.in + c.noIn;
  return {
    hasOut, hasIn, title: hasOut ? "출고 점검 결과 보고" : "출고 점검 결과 보고 (입고 기준)",
    date: `${fmtDate(now)} ${pad2(now.getHours())}:${pad2(now.getMinutes())}`,
    info: [["점검 일시", `${fmtDate(now)} ${pad2(now.getHours())}:${pad2(now.getMinutes())}`], ...(hasIn ? [["입고 파일", CG.inbFile]] : []), ...(hasOut ? [["출고 파일", CG.outFile],
      ["출고일자 구분", Object.keys(CG.mode).sort().map((d) => `${dayLabel(d)} ${CG.mode[d] === "sea" ? "선박" : "에어"}`).join(", ")]] : [])],
    headline: !hasAir ? (Q.res.length ? `입고·출고 수량이 다른 품목이 ${Q.res.length}건 있습니다.` : "입고된 품목은 모두 입고 수량 그대로 출고됐습니다.") : hasOut ? (c.sea ? `에어로 나가야 할 품목 ${c.sea}건이 선박 출고일자로 잡혀 있습니다.` : "선박 출고일자로 잡힌 에어·긴급 품목은 없습니다.")
      : `입고된 에어·긴급 품목 ${c.in}건은 에어 출고일로 출고해야 합니다.`,
    conf: (CG.lastConf || []).map((x) => ({ st: confState(x), date: dayLabel(x.date), raw: x.raw, unsure: x.unsure, cd: x.cd, nm: x.nm, maker: x.maker, remain: x.remain, need: x.need, noIn: x.noIn })),
    confWhat: hasOut ? "입고·출고" : "입고", confCut: dayLabel(confCut()), hasConf: CG.conf.size > 0,
    c, bad: (hasOut && c.sea > 0) || !!(Q && Q.c.qMore + Q.c.qUnit), hasAir, qty: Q, sumRows, groups: groups.filter((g) => g.rows.length), need,
  };
}
const stamp = () => { const d = new Date(); return `${pad2(d.getMonth() + 1)}${pad2(d.getDate())}`; };
const ST_LAB = { sea: "선박으로만 출고", inOnly: "입고됨·출고 안 됨", in: "입고됨 → 에어 출고", noIn: "입고 안 됨" };
const ST_CLR = { qMore: ["B91C1C", "FDECEC"], qUnit: ["6D28D9", "F3EEFE"], qLess: ["B45309", "FEF6E7"], qNo: ["1D4ED8", "EAF1FE"], sea: ["B91C1C", "FDECEC"], inOnly: ["B45309", "FEF6E7"], in: ["1D4ED8", "EAF1FE"], noIn: ["4B5563", "F3F4F6"] };   // [상태 글자색, 상태 칸 연한 배경] — 줄 배경은 흰색
function reportCols(D) {
  const cols = [["No", 5], ["상태", 17], ["ITEM CD", 18], ["품명", 30], ["에어", 22]];
  if (D.hasIn) cols.push(["입고 내역 (입고일자 수량 / 수주번호)", 32]);
  if (D.hasOut) cols.push(["출고 내역 (구분 날짜 수량 / 파렛트 / 주문번호)", 40]);
  return cols;
}
const reportRows = (D) => D.groups.flatMap((g) => g.rows);
const colVals = (D, r, i) => [i + 1, ST_LAB[r.st] || r.st, r.cd + (r.own ? "\n" + r.own : ""), r.nm, r.req + (r.rm ? "\n" + r.rm : ""), ...(D.hasIn ? [r.inb] : []), ...(D.hasOut ? [r.out] : [])];
// 보고서 공통 내용: 표 머리·값을 한 곳에서 만들어 엑셀·Word가 같은 모양이 되게 한다
function reportModel(D) {
  const cols = reportCols(D), RR = reportRows(D), c = D.c, Q = D.qty;
  const main = { cols: cols.map((x) => x[0]), w: cols.map((x) => x[1]),
    rows: RR.map((r, i) => colVals(D, r, i).map((v, k) => ({ v, st: k === 1 ? r.st : "", bold: k === 2, red: k === cols.length - 1 && D.hasOut && r.st === "sea" }))) };
  const cf = { cols: ["No", "상태", "ITEM CD", "품명", "Maker", "컨펌", "NEED ETD"], w: [5, 16, 18, 32, 16, 16, 14],
    rows: D.conf.map((x, i) => [i + 1, x.st, x.cd, x.nm, x.maker, x.date + (x.unsure ? "\n수량·일정 미확정" : ""), x.need].map((v, k) => ({ v, st: k === 1 ? (x.noIn ? "sea" : "inOnly") : "", bold: k === 2 }))) };
  const qt = Q && { cols: ["No", "상태", "ITEM CD", "품명", `입고 (${Q.inSpan})`, `출고 (${Q.outSpan})`, "차이"], w: [5, 16, 18, 28, 26, 30, 12],
    rows: Q.res.map((r, i) => [i + 1, QST[r.st][0].replace("⚠ ", ""), r.cd + (r.own && r.own !== r.cd ? "\n" + r.own : ""), r.nm + (r.vend ? "\n" + r.vend : ""),
      r.inQ + "\n" + r.ins.map(qInLine).join("\n"), r.outQ + "\n" + (r.outs.map(qOutLine).join("\n") || "출고 내역 없음"), r.diff]
      .map((v, k) => ({ v, st: k === 1 ? r.st : "", bold: k === 2 || k === 6, red: k === 6 && r.st === "qMore" }))) };
  const firstLine = (t) => String(t || "").split("\n")[0];
  const more = (arr, n) => (arr.length > n ? [`외 ${arr.length - n}건 (아래 표 참고)`] : []);
  // 요약 — 결론 문장(□) → 근거(▪) → 조치(⇒) 순서. 섹션 맨 앞 문장도 같은 결론 문장을 쓴다.
  const pts = {};
  if (D.hasAir) {
    const g = (st) => (D.groups.find((x) => x.st === st) || { rows: [] }).rows, n = c.sea + c.mix + c.air + c.none + c.inOnly + c.in + c.noIn;
    if (D.hasOut) {
      const sea = g("sea"), io = g("inOnly");
      pts.air = { bad: c.sea + (D.hasIn ? c.inOnly : 0) > 0,
        lead: c.sea ? `에어·긴급 품목 ${n}건 중 ${c.sea}건이 선박 출고일자로 잡혀 있어 즉시 수정이 필요하다.` : `에어·긴급 품목 ${n}건 중 선박 출고일자로 잡힌 품목은 없다.`,
        subs: [...sea.slice(0, 3).map((r) => `${r.cd} ${r.nm} → ${firstLine(r.out)}`), ...more(sea, 3),
          ...(io.length ? [`입고됐지만 출고가 안 잡힌 에어·긴급 품목 ${io.length}건`] : []), `에어로 출고 ${c.air + c.mix}건 (에어·선박 나눠 출고 ${c.mix}건 포함, 정상)`],
        act: c.sea ? "전산 출고일자를 에어 날짜로 고치고, 실물이 선박 파렛트에 실렸는지 바로 확인" : io.length ? "입고된 에어·긴급 품목을 에어 출고일로 출고 처리" : "" };
    } else {
      pts.air = { bad: false, lead: `입고된 에어·긴급 품목 ${c.in}건은 전산 출고를 잡을 때 에어 출고일로 잡아야 한다.`,
        subs: [...g("in").slice(0, 3).map((r) => `${r.cd} ${r.nm} — 입고 ${firstLine(r.inb)}`), ...more(g("in"), 3), ...(c.noIn ? [`입고 안 된 에어·긴급 품목 ${c.noIn}건`] : [])],
        act: c.noIn ? "입고 안 된 품목은 업체에 입고 일정 확인" : "" };
    }
  }
  if (Q) {
    const hot = Q.res.filter((r) => r.st === "qMore" || r.st === "qUnit");
    pts.qty = { bad: hot.length > 0,
      lead: Q.res.length ? `입고 수량과 출고 수량이 다른 품목이 ${Q.res.length}건 있으며, 이 중 ${hot.length}건은 입고보다 많이 출고됐거나 단위가 달라 확인이 필요하다.` : `입고 ${Q.items}품목 모두 입고 수량 그대로 출고됐다.`,
      subs: Q.res.length ? [...hot.slice(0, 3).map((r) => `${r.cd} ${r.nm}: 입고 ${r.inQ} → 출고 ${r.outQ} (${r.diff})`), ...more(hot, 3),
        `입고보다 적게 출고 ${Q.c.qLess}건 · 입고됨·출고 안 됨 ${Q.c.qNo}건 (입고 ${Q.inSpan}, 출고 ${Q.outSpan} 기준)`] : [],
      act: Q.res.length ? "많이 출고·단위 다름은 중복 출고인지 바로 확인하고, 적게 출고·출고 안 됨은 다음 출고 예정인지 확인" : "" };
  }
  if (D.hasConf) pts.conf = { bad: D.conf.length > 0,
    lead: D.conf.length ? `컨펌 날짜(기준일 ${D.confCut})가 지났는데 ${D.confWhat} 안 된 자재가 ${D.conf.length}건 있다.` : `기준일(${D.confCut})까지 컨펌된 자재는 모두 ${D.confWhat}됐다.`,
    subs: D.conf.slice(0, 3).map((x) => `${x.cd} ${x.nm} — 컨펌 ${x.date}, ${x.st}`).concat(more(D.conf, 3)), act: D.conf.length ? "업체에 입고 일정 확인 후 입고·출고 처리" : "" };
  const prevent = ["입고 후: 입고 파일로 에어·긴급 품목을 확인하고, 출고를 잡을 때 에어 출고일로 처리", "출고를 잡은 직후, 실물 출하 전: 출고 파일로 선박 출고일자에 잡힌 에어 품목이 없는지 확인"];
  if (Q) prevent.push("출고를 잡은 뒤: 입고·출고 파일을 같이 넣어 입고 수량과 출고 수량이 다른 품목이 없는지 확인");
  // 본문 섹션: 번호, 제목, 결론 문장, 표 위 한 줄 메시지, 표 제목, 주
  const secs = [];
  if (D.hasAir) secs.push({ key: "air", title: D.hasOut ? "에어·긴급 품목 출고일자 점검" : "에어·긴급 품목 입고 점검", pt: pts.air, tbl: main,
    msg: D.need ? `조치가 필요한 품목 ${D.need}건` : "조치가 필요한 품목 없음", cap: "조치 필요 품목", empty: "조치가 필요한 품목이 없습니다.",
    notes: ["에어·선박 나눠 출고와 에어로 출고된 품목은 정상이라 표에서 뺐다.", ...(D.hasOut ? [`출고일자 구분: ${D.info.find((x) => x[0] === "출고일자 구분")[1]}`] : [])] });
  if (Q) secs.push({ key: "qty", title: "입고·출고 수량 대조", pt: pts.qty, tbl: qt, msg: `입고 ${Q.items}품목 중 수량이 다른 품목 ${Q.res.length}건`, cap: "입고·출고 수량이 다른 품목",
    empty: "입고된 품목은 모두 입고 수량 그대로 출고됐습니다.", notes: ["품목별 입고 합계와 출고 합계를 비교했다.", ...(Q.c.eqLast ? [`합계는 달라도 마지막 입고일 수량이 출고 수량과 같은 ${Q.c.eqLast}품목은 맞음으로 봤다.`] : []), "두 파일의 날짜 범위가 다르면 다음 주에 나갈 물량이 '출고 안 됨'으로 보일 수 있다.",
      ...(Q.onlyOut.length ? [`입고 파일에 없는데 출고된 품목 ${Q.onlyOut.length}건은 이전 재고일 수 있어 표에서 뺐다.`] : [])] });
  if (D.hasConf) secs.push({ key: "conf", title: "에어 컨펌 자재 입고·출고 점검", pt: pts.conf, tbl: cf, msg: `컨펌 날짜가 지났는데 ${D.confWhat} 안 된 자재 ${D.conf.length}건`, cap: `${D.confWhat} 안 된 컨펌 자재 (기준일 ${D.confCut})`,
    empty: "해당 자재가 없습니다.", notes: ["컨펌 날짜가 기준일 이전인 자재만 봤다."] });
  const points = secs.map((x) => x.pt);
  const src = [D.hasIn && `입고 파일(${CG.inbFile})`, D.hasOut && `출고 파일(${CG.outFile})`, D.hasAir && "에어·긴급 목록", D.hasConf && "에어 컨펌 표"].filter(Boolean).join(", ");
  return { secs, points, prevent, src };
}
const NAVY = "1F3864", C_LINE = "BFC5CF", C_DOT = "A6A6A6", C_SUB = "595959", C_LIGHT = "DEE6F1";
const tw = (t) => [...String(t)].reduce((a, ch) => a + (ch.charCodeAt(0) > 0x2e80 ? 1.8 : 1), 0);   // 한글은 두 칸 가까이

// ---------------------------------------------------------------- 엑셀 (.xlsx) — 가로 A4 한 장 너비에 맞춰 인쇄
const REST_MIN = 30;   // 「적게 출고 · 출고 안 됨」이 이보다 많으면 보고서 표에 다 싣지 않고 둘째 시트에 한 줄씩
/** 둘째 시트: 적게 출고 · 출고 안 됨 품목을 한 줄에 하나씩. 거르기 · 틀 고정 */
function restSheet(rest) {
  const cols = [["No", 6], ["상태", 20], ["ITEM CD", 15], ["자사 코드", 15], ["품명", 34], ["업체", 22], ["입고 합계", 14], ["출고 합계", 14], ["차이", 14], ["마지막 입고", 22], ["입고 내역", 60], ["출고 내역", 60]];
  const ln = { style: "thin", color: { rgb: "D9D9D9" } }, bd = { top: ln, bottom: ln, left: ln, right: ln }, ws = {};
  const put = (r, c, v, s) => { ws[XLSX.utils.encode_cell({ r, c })] = { v, t: typeof v === "number" ? "n" : "s", s }; };
  cols.forEach(([h], c) => put(0, c, h, { border: bd, font: { name: "맑은 고딕", sz: 10, bold: true, color: { rgb: "FFFFFF" } }, fill: { fgColor: { rgb: NAVY } }, alignment: { horizontal: "center", vertical: "center" } }));
  rest.forEach((r, i) => {
    const li = r.ins[r.ins.length - 1];
    [i + 1, QST[r.st][0], r.cd, r.own !== r.cd ? r.own || "" : "", r.nm, r.vend, r.inQ, r.outQ, r.diff, li ? qInLine({ ...li, ord: "" }) : "", r.ins.map(qInLine).join(", "), r.outs.map(qOutLine).join(", ")].forEach((v, c) => {
      const [fc, bg] = c === 1 ? ST_CLR[r.st] : ["1F1F1F", "FFFFFF"];
      put(i + 1, c, v, { border: bd, font: { name: "맑은 고딕", sz: 10, bold: c === 1 || c === 2, color: { rgb: fc } }, fill: { fgColor: { rgb: bg } }, alignment: { vertical: "center", horizontal: c < 2 ? "center" : c >= 6 && c <= 8 ? "right" : "left" } });
    });
  });
  ws["!ref"] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: rest.length, c: cols.length - 1 } });
  ws["!cols"] = cols.map(([, w]) => ({ wch: w })); ws["!rows"] = [{ hpt: 24 }, ...rest.map(() => ({ hpt: 18 }))];
  ws["!autofilter"] = { ref: ws["!ref"] }; ws["!margins"] = { left: 0.4, right: 0.4, top: 0.5, bottom: 0.6, header: 0.2, footer: 0.25 };
  return ws;
}
async function downloadXlsx() {
  const D = reportData(), M = reportModel(D), Q = D.qty;
  const rest = Q ? Q.res.filter((r) => r.st === "qLess" || r.st === "qNo") : [], split = rest.length > REST_MIN, REST = "적게 출고·출고 안 됨";
  if (split) {   // 보고서에는 바로 볼 것(많이 출고 · 단위 다름)만
    const x = M.secs.find((s) => s.key === "qty"), hot = Q.res.length - rest.length;
    x.tbl.rows = x.tbl.rows.slice(0, hot);   // Q.res는 많이 출고 · 단위 다름이 먼저
    x.msg = `입고 ${Q.items}품목 중 많이 출고 · 단위 다름 ${hot}건`; x.cap = "입고보다 많이 출고 · 단위 다른 품목"; x.empty = "입고보다 많이 출고됐거나 단위가 다른 품목은 없습니다.";
    x.notes.push(`적게 출고 · 출고 안 됨 ${rest.length}건은 「${REST}」 시트에 한 줄씩 있다.`);
    x.pt.subs.push(`적게 출고 · 출고 안 됨은 입고 파일 기간(${Q.inSpan}) 전체 합계와 견준 것이라, 지난 출고분이 섞이면 많게 나온다. 이번 출고분 입고만 뽑아 넣으면 줄어든다`);
  }
  const W = Math.max(...M.secs.map((x) => x.tbl.cols.length), 4);
  const widths = Array.from({ length: W }, (_, i) => Math.max(...M.secs.map((x) => x.tbl.w[i] || 0)) || 14);
  const totW = widths.reduce((a, b) => a + b, 0);
  const thin = { style: "thin", color: { rgb: C_LINE } }, dot = { style: "dotted", color: { rgb: C_DOT } }, nv = { style: "medium", color: { rgb: NAVY } };
  const F = (o = {}) => Object.assign({ name: "맑은 고딕", sz: 10, color: { rgb: "1F1F1F" } }, o);
  const cells = [], merges = [], hts = []; let R = 0;
  const put = (c, v, st) => { cells.push([R, c, v, st]); };
  const H = (t, sz, ind = 0) => Math.max(sz * 1.45 + 4, Math.ceil(tw(t) / Math.max(10, (totW - ind * 2) * (10 / sz) * 1.05)) * sz * 1.45 + 6);
  const line = (v, st, h, span = W, from = 0) => { put(from, v, st); for (let c = from + 1; c < from + span; c++) put(c, "", st); if (span > 1) merges.push({ s: { r: R, c: from }, e: { r: R, c: from + span - 1 } }); hts[R] = { hpt: h || H(v, (st.font && st.font.sz) || 10) }; R++; };
  const gap = (h = 8) => { hts[R] = { hpt: h }; R++; };
  const keep = new Set(), K = () => keep.add(R - 1);   // 이 줄은 다음 줄과 같은 쪽에 (인쇄 쪽 나눔용)
  const bar = () => { keep.add(R); put(0, "", { fill: { fgColor: { rgb: NAVY } } }); put(1, "", { fill: { fgColor: { rgb: NAVY } } }); hts[R] = { hpt: 5 }; R++; };
  const table = (T) => {
    T.cols.forEach((h, c) => put(c, h, { border: { top: nv, bottom: thin, left: c ? thin : undefined, right: c < T.cols.length - 1 ? thin : undefined }, font: F({ bold: true, color: { rgb: "FFFFFF" } }), fill: { fgColor: { rgb: NAVY } }, alignment: { horizontal: "center", vertical: "center", wrapText: true } }));
    hts[R] = { hpt: 24 }; R++; K();
    T.rows.forEach((row, ri) => {
      const last = ri === T.rows.length - 1;
      const lines = Math.max(1, ...row.map((x, c) => String(x.v).split("\n").reduce((a, seg) => a + Math.max(1, Math.ceil(tw(seg) / Math.max(4, (widths[c] || 10) - 1.5))), 0)));
      row.forEach((x, c) => { const [fc, bg] = x.st ? ST_CLR[x.st] || [] : [];
        put(c, x.v, { border: { top: dot, bottom: last ? nv : dot, left: c ? thin : undefined, right: c < row.length - 1 ? thin : undefined },
          font: F({ bold: x.bold || !!x.st || x.red, color: { rgb: x.st ? fc : x.red ? "B91C1C" : "1F1F1F" } }), fill: { fgColor: { rgb: x.st ? bg : "FFFFFF" } },
          alignment: { vertical: "center", wrapText: true, horizontal: c === 0 || x.st || x.center ? "center" : "left" } }); });
      hts[R] = { hpt: Math.min(409, Math.max(22, lines * 13.5 + 6)) }; R++;
    });
  };
  const note = (t) => line(t, { font: F({ sz: 8.5, color: { rgb: C_SUB } }), alignment: { vertical: "top", wrapText: true } });
  let tno = 0;
  const caption = (msg, cap, narrow) => {
    line(msg, { font: F({ sz: 9.5, bold: true, color: { rgb: NAVY } }), border: { top: nv }, alignment: { vertical: "center" } }, 20); K();
    line(`[표 ${++tno}] ${cap}`, { font: F({ sz: 10.5, bold: true }), alignment: { horizontal: "center", vertical: "center" } }, 20, narrow ? 4 : W); K();
  };
  // 제목
  bar();
  line(D.title, { font: F({ sz: 20, bold: true, color: { rgb: NAVY } }), alignment: { vertical: "center" } }, 36);
  line(D.info.map(([k, v]) => `${k}  ${v}`).join("     |     "), { font: F({ sz: 9, color: { rgb: C_SUB } }), alignment: { wrapText: true } });
  gap(10);
  // 요약 상자: □ 결론 → ▪ 근거 → ⇒ 조치
  const box = [];
  box.push(["점검 요약", { sz: 13, bold: true, color: { rgb: NAVY } }, 0]);
  M.points.forEach((p) => {
    box.push([`□ ${p.lead}`, { sz: 11, bold: true, color: { rgb: NAVY } }, 1]);
    p.subs.forEach((t) => box.push([`▪ ${t}`, { sz: 9.5 }, 2]));
    if (p.act) box.push([`⇒ ${p.act}`, { sz: 10, bold: true, color: { rgb: p.bad ? "B91C1C" : NAVY } }, 2]);
  });
  box.forEach(([t, f, ind], i) => {
    const b = { left: nv, right: nv, top: i === 0 ? nv : undefined, bottom: i === box.length - 1 ? nv : undefined };
    put(0, "   ".repeat(ind) + t, { font: F(f), border: { left: nv, top: b.top, bottom: b.bottom }, alignment: { vertical: "center", wrapText: true } });
    for (let c = 1; c < W; c++) put(c, "", { border: { right: c === W - 1 ? nv : undefined, top: b.top, bottom: b.bottom } });
    merges.push({ s: { r: R, c: 0 }, e: { r: R, c: W - 1 } }); hts[R] = { hpt: H(t, f.sz, ind) + (i === 0 ? 8 : 0) }; R++; if (i < box.length - 1) K();
  });
  gap(12);
  // [표 1] 요약 숫자
  caption("점검 결과 한눈에", "점검 결과 요약", true);
  D.sumRows.forEach(([k, v], i) => {
    const last = i === D.sumRows.length - 1, hot = /조치/.test(k) && v;
    const bd = { top: i === 0 ? nv : dot, bottom: last ? nv : dot };
    put(0, k, { border: bd, font: F(), alignment: { vertical: "center", indent: 1 } });
    for (let c = 1; c < 3; c++) put(c, "", { border: bd });
    put(3, v, { border: Object.assign({ left: thin }, bd), font: F({ bold: true, color: { rgb: hot ? "B91C1C" : "1F1F1F" } }), fill: { fgColor: { rgb: hot ? "FDECEC" : "F2F5FA" } }, alignment: { horizontal: "center", vertical: "center" } });
    merges.push({ s: { r: R, c: 0 }, e: { r: R, c: 2 } }); hts[R] = { hpt: 20 }; R++;
  });
  note(`자료: ${M.src}`);
  // 본문
  M.secs.forEach((x, i) => {
    gap(16); bar();
    line(`${i + 1}. ${x.title}`, { font: F({ sz: 14, bold: true, color: { rgb: NAVY } }), alignment: { vertical: "center" } }, 26); K();
    line(`${i + 1}-1.  ${x.pt.lead}`, { font: F({ sz: 10.5, bold: true, color: { rgb: NAVY } }), alignment: { vertical: "center", wrapText: true } }); K();
    if (x.pt.act) { line(`      ⇒ ${x.pt.act}`, { font: F({ sz: 10, bold: true, color: { rgb: x.pt.bad ? "B91C1C" : NAVY } }), alignment: { vertical: "center", wrapText: true } }); K(); }
    gap(6); K();
    caption(x.msg, x.cap);
    if (!x.tbl.rows.length) line(x.empty, { font: F({ color: { rgb: "166534" } }) }, 20);
    else table({ cols: x.tbl.cols.slice(0, W), rows: x.tbl.rows.map((r) => r.slice(0, W)) });
    x.notes.forEach((t, k) => note(`${k ? "    " : "주: "}${k + 1}) ${t}`));
    note(`자료: ${M.src}`);
  });
  gap(16); bar();
  line(`${M.secs.length + 1}. 재발 방지`, { font: F({ sz: 14, bold: true, color: { rgb: NAVY } }), alignment: { vertical: "center" } }, 26); K();
  M.prevent.forEach((t) => line(`▪ ${t}`, { font: F({ sz: 10 }), alignment: { vertical: "center", wrapText: true, indent: 1 } }));

  // 쪽 나눔: 가로 A4 한 쪽 너비에 맞춘 배율로 한 쪽 높이를 어림하고, 제목·표 머리가 다음 줄과 떨어지지 않게 끊는다
  const contentPt = widths.reduce((a, w) => a + (Math.floor(w * 7 + 5) * 0.75), 0), scale = Math.min(1, 784 / contentPt);
  const pageH = (595 - 1.1 * 72 - 24) / scale, rh = (r) => (hts[r] && hts[r].hpt) || 15, breaks = [];
  for (let r = 0, used = 0; r < R; ) {
    let g = r; while (keep.has(g) && g < R - 1) g++;
    let gh = 0; for (let k = r; k <= g; k++) gh += rh(k);
    if (used > 0 && used + gh > pageH) { breaks.push(r); used = 0; }
    used += gh; r = g + 1;
    while (used > pageH) used -= pageH;   // 한 쪽보다 긴 줄 묶음
  }
  const ws = {};
  for (const [r, c, v, st] of cells) ws[XLSX.utils.encode_cell({ r, c })] = { v: v == null ? "" : v, t: typeof v === "number" ? "n" : "s", s: st };
  ws["!ref"] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: R - 1, c: W - 1 } });
  ws["!cols"] = widths.map((w) => ({ wch: w })); ws["!merges"] = merges; ws["!rows"] = hts;
  ws["!margins"] = { left: 0.4, right: 0.4, top: 0.5, bottom: 0.6, header: 0.2, footer: 0.25 };
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "출고 점검 보고");
  if (split) {
    XLSX.utils.book_append_sheet(wb, restSheet(rest), REST);
    wb.Workbook = { Names: [{ Name: "_xlnm.Print_Titles", Sheet: 1, Ref: `'${REST}'!$1:$1` }, { Name: "_xlnm.Print_Area", Sheet: 1, Ref: `'${REST}'!$A$1:$J$${rest.length + 1}` }] };
  }
  let bytes = XLSX.write(wb, { type: "array", bookType: "xlsx" });
  try {   // 인쇄 설정(가로 A4, 너비 1쪽, 눈금선 숨김, 쪽 번호) — SheetJS 가 쓰지 않아 직접 넣는다
    const z = await JSZip.loadAsync(bytes);
    for (const [f, brks, pane] of [["xl/worksheets/sheet1.xml", breaks, ""], ...(split ? [["xl/worksheets/sheet2.xml", [], '<pane xSplit="3" ySplit="1" topLeftCell="D2" activePane="bottomRight" state="frozen"/>']] : [])]) {
    let x = await z.file(f).async("string");
    x = x.replace(/(<worksheet[^>]*>)/, '$1<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>')
      .replace(/<sheetViews>.*?<\/sheetViews>/s, `<sheetViews><sheetView showGridLines="0" workbookViewId="0">${pane}</sheetView></sheetViews>`)   // 통째로 바꾼다. 태그를 덧붙이면 두 번 들어가 엑셀이 「복구」를 묻는다
      .replace(/(<pageMargins[^>]*\/>)/, '$1<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/><headerFooter><oddFooter>&amp;C&amp;9&lt; &amp;P / &amp;N &gt;</oddFooter></headerFooter>'
        + (brks.length ? `<rowBreaks count="${brks.length}" manualBreakCount="${brks.length}">${brks.map((b) => `<brk id="${b}" max="16383" man="1"/>`).join("")}</rowBreaks>` : ""));
    z.file(f, x);
    }
    bytes = await z.generateAsync({ type: "uint8array" });
  } catch (e) { /* 인쇄 설정을 못 넣어도 내용은 그대로 받는다 */ }
  download(new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }), `${stamp()} 출고 점검 보고.xlsx`);
}

// ---------------------------------------------------------------- Word (.docx) — 가로 A4, 맑은 고딕
const xe = (s) => String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
function wRun(text, o = {}) {
  const pr = `<w:rPr><w:rFonts w:ascii="맑은 고딕" w:hAnsi="맑은 고딕" w:eastAsia="맑은 고딕"/>${o.b ? "<w:b/>" : ""}${o.color ? `<w:color w:val="${o.color}"/>` : ""}<w:sz w:val="${Math.round((o.sz || 10) * 2)}"/></w:rPr>`;
  return String(text).split("\n").map((t, i) => `<w:r>${pr}${i ? "<w:br/>" : ""}<w:t xml:space="preserve">${xe(t)}</w:t></w:r>`).join("");
}
function wPara(runs, o = {}) {
  const ppr = `<w:pPr>${o.keep ? "<w:keepNext/>" : ""}<w:spacing w:before="${o.before || 0}" w:after="${o.after == null ? 80 : o.after}"/>${o.ind || o.hang || o.indR ? `<w:ind w:left="${(o.ind || 0) + (o.hang || 0)}"${o.indR ? ` w:right="${o.indR}"` : ""}${o.hang ? ` w:hanging="${o.hang}"` : ""}/>` : ""}${o.jc ? `<w:jc w:val="${o.jc}"/>` : ""}`
    + (o.bt || o.bb ? `<w:pBdr>${o.bt ? `<w:top w:val="single" w:sz="${o.btsz || 12}" w:space="3" w:color="${o.bt}"/>` : ""}${o.bb ? `<w:bottom w:val="single" w:sz="${o.bbsz || 8}" w:space="2" w:color="${o.bb}"/>` : ""}</w:pBdr>` : "")
    + (o.shade ? `<w:shd w:val="clear" w:color="auto" w:fill="${o.shade}"/>` : "") + "</w:pPr>";
  return `<w:p>${ppr}${runs}</w:p>`;
}
const TOTAL = 15398;
function wTable(cols, widths, rows, o = {}) {   // widths: 비율 → 본문 너비(twip)에 맞춤
  const total = o.w || TOTAL, sum = widths.reduce((a, b) => a + b, 0), tw2 = widths.map((w) => Math.round((w / sum) * total));
  const nv = `w:val="single" w:sz="12" w:color="${NAVY}"`, dt = `w:val="dotted" w:sz="4" w:color="${C_DOT}"`, vl = `w:val="single" w:sz="4" w:color="${C_LINE}"`;
  const cell = (inner, w, x = {}) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${x.fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${x.fill}"/>` : ""}<w:vAlign w:val="center"/></w:tcPr>${inner}</w:tc>`;
  const p = (runs, jc) => wPara(runs, { after: 0, jc, keep: o.keep });
  const head = o.noHead ? "" : `<w:tr><w:trPr><w:tblHeader/></w:trPr>${cols.map((h, i) => cell(p(wRun(h, { b: true, color: "FFFFFF", sz: 9.5 }), "center"), tw2[i], { fill: NAVY })).join("")}</w:tr>`;
  const body = rows.map((row) => `<w:tr>${Math.max(...row.map((x) => String(x.v).split("\n").length)) <= 6 ? "<w:trPr><w:cantSplit/></w:trPr>" : ""}${row.map((x, i) => {
    const [fc, bg] = x.st ? ST_CLR[x.st] || [] : [];
    const [first, ...rest] = String(x.v).split("\n");
    const runs = wRun(first, { b: x.bold || !!x.st || x.red || x.hot, color: x.st ? fc : x.red || x.hot ? "B91C1C" : undefined, sz: x.bold ? 10 : 9.5 })
      + (rest.length ? wRun("\n" + rest.join("\n"), { color: x.red ? "B91C1C" : C_SUB, sz: 8.5, b: x.red }) : "");
    return cell(p(runs, (i === 0 && !o.noHead) || x.st || x.center ? "center" : undefined), tw2[i], { fill: x.st ? bg : x.fill });
  }).join("")}</w:tr>`).join("");
  return `<w:tbl><w:tblPr><w:tblW w:w="${total}" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblBorders><w:top ${nv}/><w:left w:val="nil"/><w:bottom ${nv}/><w:right w:val="nil"/><w:insideH ${dt}/><w:insideV ${vl}/></w:tblBorders>`
    + `<w:tblCellMar><w:top w:w="50" w:type="dxa"/><w:left w:w="100" w:type="dxa"/><w:bottom w:w="50" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar></w:tblPr>`
    + `<w:tblGrid>${tw2.map((w) => `<w:gridCol w:w="${w}"/>`).join("")}</w:tblGrid>${head}${body}</w:tbl>`;
}
const wBar = () => wPara("", { keep: true, after: 0, bt: NAVY, btsz: 36, indR: TOTAL - 2600 });
function wBox(inner) {   // 남색 테두리 상자 (요약)
  const b = `w:val="single" w:sz="10" w:color="${NAVY}"`;
  return `<w:tbl><w:tblPr><w:tblW w:w="${TOTAL}" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblBorders><w:top ${b}/><w:left ${b}/><w:bottom ${b}/><w:right ${b}/></w:tblBorders><w:tblCellMar><w:top w:w="160" w:type="dxa"/><w:left w:w="240" w:type="dxa"/><w:bottom w:w="120" w:type="dxa"/><w:right w:w="240" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="${TOTAL}"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="${TOTAL}" w:type="dxa"/></w:tcPr>${inner}</w:tc></w:tr></w:tbl>`;
}
async function downloadDoc() {
  const D = reportData(), M = reportModel(D), out = [];
  const note = (t, k) => out.push(wPara(wRun(t, { sz: 8.5, color: C_SUB }), { after: 0, ind: k ? 300 : 0 }));
  let tno = 0;
  const caption = (msg, cap, w) => {
    out.push(wPara(wRun(msg, { b: true, sz: 9.5, color: NAVY }), { before: 120, after: 40, keep: true, bt: NAVY, btsz: 12 }));
    out.push(wPara(wRun(`[표 ${++tno}] ${cap}`, { b: true, sz: 10.5 }), { after: 60, keep: true, jc: "center", indR: w ? TOTAL - w : 0 }));
  };
  // 제목
  out.push(wBar());
  out.push(wPara(wRun(D.title, { b: true, sz: 22, color: NAVY }), { before: 120, after: 40 }));
  out.push(wPara(wRun(D.info.map(([k, v]) => `${k}  ${v}`).join("    |    "), { sz: 9, color: C_SUB }), { after: 200 }));
  // 요약 상자
  const bx = [wPara(wRun("점검 요약", { b: true, sz: 13, color: NAVY }), { after: 120 })];
  M.points.forEach((p) => {
    bx.push(wPara(wRun("□ ", { b: true, sz: 11.5, color: NAVY }) + wRun(p.lead, { b: true, sz: 11.5, color: NAVY }), { before: 60, after: 60, hang: 300 }));
    p.subs.forEach((t) => bx.push(wPara(wRun("▪ " + t, { sz: 10 }), { after: 30, ind: 300, hang: 200 })));
    if (p.act) bx.push(wPara(wRun("⇒ " + p.act, { b: true, sz: 10.5, color: p.bad ? "B91C1C" : NAVY }), { before: 40, after: 80, ind: 300, hang: 260 }));
  });
  out.push(wBox(bx.join("")));
  // [표 1]
  out.push(wPara("", { after: 60 }));
  caption("점검 결과 한눈에", "점검 결과 요약", 7600);
  out.push(wTable(["구분", "건수"], [5, 1], D.sumRows.map(([k, v]) => [{ v: k }, { v, bold: true, center: true, hot: /조치/.test(k) && v, fill: /조치/.test(k) && v ? "FDECEC" : "F2F5FA" }]), { w: 7600, noHead: true, keep: true }));
  note(`자료: ${M.src}`);
  // 본문
  M.secs.forEach((x, i) => {
    out.push(wPara("", { before: 200, after: 0 })); out.push(wBar());
    out.push(wPara(wRun(`${i + 1}. ${x.title}`, { b: true, sz: 15, color: NAVY }), { before: 80, after: 120, keep: true }));
    out.push(wPara(wRun(`${i + 1}-1.  `, { b: true, sz: 11, color: NAVY }) + wRun(x.pt.lead, { b: true, sz: 11, color: NAVY })
      , { after: x.pt.act ? 40 : 120, keep: true }));
    if (x.pt.act) out.push(wPara(wRun("⇒ " + x.pt.act, { b: true, sz: 10.5, color: x.pt.bad ? "B91C1C" : NAVY }), { after: 120, ind: 420, keep: true }));
    caption(x.msg, x.cap);
    out.push(x.tbl.rows.length ? wTable(x.tbl.cols, x.tbl.w, x.tbl.rows) : wPara(wRun(x.empty, { color: "166534" })));
    x.notes.forEach((t, k) => note(`${k ? "" : "주: "}${k + 1}) ${t}`, k));
    note(`자료: ${M.src}`);
  });
  out.push(wPara("", { before: 200, after: 0 })); out.push(wBar());
  out.push(wPara(wRun(`${M.secs.length + 1}. 재발 방지`, { b: true, sz: 15, color: NAVY }), { before: 80, after: 120, keep: true }));
  M.prevent.forEach((t) => out.push(wPara(wRun("▪ " + t, { sz: 10.5 }), { after: 60, ind: 200, hang: 200 })));
  const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  const fld = (code) => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
  const footer = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr ${NS}><w:p><w:pPr><w:jc w:val="center"/><w:rPr><w:sz w:val="18"/><w:color w:val="${C_SUB}"/></w:rPr></w:pPr><w:r><w:rPr><w:sz w:val="18"/><w:color w:val="${C_SUB}"/></w:rPr><w:t xml:space="preserve">&lt; </w:t></w:r>${fld("PAGE")}<w:r><w:rPr><w:sz w:val="18"/><w:color w:val="${C_SUB}"/></w:rPr><w:t xml:space="preserve"> / </w:t></w:r>${fld("NUMPAGES")}<w:r><w:rPr><w:sz w:val="18"/><w:color w:val="${C_SUB}"/></w:rPr><w:t xml:space="preserve"> &gt;</w:t></w:r></w:p></w:ftr>`;
  const doc = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${out.join("")}`
    + `<w:sectPr><w:footerReference w:type="default" r:id="rId2"/><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="360" w:footer="360" w:gutter="0"/></w:sectPr></w:body></w:document>`;
  const z = new JSZip();
  z.file("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>');
  z.file("_rels/.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  z.file("word/_rels/document.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/></Relationships>');
  z.file("word/styles.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="맑은 고딕" w:hAnsi="맑은 고딕" w:eastAsia="맑은 고딕" w:cs="맑은 고딕"/><w:sz w:val="20"/><w:lang w:val="ko-KR" w:eastAsia="ko-KR"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="80" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>');
  z.file("word/footer1.xml", footer);
  z.file("word/document.xml", doc);
  const blob = await z.generateAsync({ type: "blob", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
  download(blob, `${stamp()} 출고 점검 보고.docx`);
}
