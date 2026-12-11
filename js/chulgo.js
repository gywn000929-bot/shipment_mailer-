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
const inTxt = (r) => r.ins.map((o) => `${dayLabel(o.day)} ${fmtNum(o.qty) || 0}${o.unit ? " " + o.unit : ""}${o.ord ? " / " + o.ord : ""}`);
function render() {
  const box = $("cgResult");
  const hasOut = CG.out.length > 0, hasIn = CG.inb.length > 0;
  if (!(hasOut || hasIn) || !CG.air.size) {
    $("cgDays").innerHTML = "";
    box.innerHTML = `<div class="hint">${!(hasOut || hasIn) ? "① 출고 또는 입고 파일을 넣어 주세요." : ""} ${!CG.air.size ? "② 에어·긴급 품목(리스트 엑셀 또는 붙여 넣기)을 넣어 주세요." : ""}</div>`;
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
  box.innerHTML = sum + counts + `<div class="tw"><table class="cgTbl"><thead><tr><th>상태</th><th>ITEM CD</th><th>품명</th><th>에어 근거</th>${hasIn ? "<th>입고 내역 (입고일자 · 수량 · 수주번호)</th>" : ""}${hasOut ? "<th>출고 내역 (출고일자 · 수량 · 파렛트 · 주문번호)</th>" : ""}</tr></thead><tbody>${rowsHtml}</tbody></table></div>`;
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
function copyText() {
  if (!CG.out.length) {
    const res = (CG.last || []).filter((r) => r.st === "in");
    const t = [`[출고 점검 · 입고 기준] 입고된 에어·긴급 품목 ${res.length}건 → 에어 출고일로 출고`, ...res.map((r) => `${r.it.cd}\t${r.nm}\t입고 ${inTxt(r).join(" / ")}`), ...confLines()].join("\n");
    return (navigator.clipboard ? navigator.clipboard.writeText(t) : Promise.reject()).then(() => toast("복사했습니다."), () => { prompt("아래 내용을 복사하세요", t); });
  }
  const res = (CG.last || []).filter((r) => r.st === "sea");
  const lines = [`[출고 점검] 에어·긴급 품목 중 선박 출고일자로 잡힌 품목 ${res.length}건`];
  for (const r of res) lines.push(`${r.it.cd}\t${r.nm}\t` + r.rows.map((o) => `${CG.mode[o.day] === "sea" ? "선박" : "에어"} ${dayLabel(o.day)} ${fmtNum(o.qty) || 0}${o.plt ? " PLT " + o.plt : ""}`).join(" / "));
  const t = lines.concat(confLines()).join("\n");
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
  const all = CG.last || [], hasOut = CG.out.length > 0, hasIn = CG.inb.length > 0;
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
  const sumRows = hasOut
    ? [["에어·긴급 품목", all.length], ["선박 출고일자로 잡힘 (조치 필요)", c.sea], ...(hasIn && c.inOnly ? [["입고됨 · 출고 안 됨 (조치 필요)", c.inOnly]] : []), ["에어로 출고 (정상, 에어·선박 나눔 포함)", c.air + c.mix], ["출고 내역 없음", c.none]]
    : [["에어·긴급 품목", all.length], ["입고됨 → 에어 출고일로 출고", c.in], ["입고 안 됨", c.noIn]];
  const need = hasOut ? c.sea + (hasIn ? c.inOnly : 0) : c.in + c.noIn;
  return {
    hasOut, hasIn, title: hasOut ? "출고 점검 결과 보고" : "출고 점검 결과 보고 (입고 기준)",
    date: `${fmtDate(now)} ${pad2(now.getHours())}:${pad2(now.getMinutes())}`,
    info: [["점검 일시", `${fmtDate(now)} ${pad2(now.getHours())}:${pad2(now.getMinutes())}`], ...(hasIn ? [["입고 파일", CG.inbFile]] : []), ...(hasOut ? [["출고 파일", CG.outFile],
      ["출고일자 구분", Object.keys(CG.mode).sort().map((d) => `${dayLabel(d)} ${CG.mode[d] === "sea" ? "선박" : "에어"}`).join(", ")]] : [])],
    headline: hasOut ? (c.sea ? `에어로 나가야 할 품목 ${c.sea}건이 선박 출고일자로 잡혀 있습니다.` : "선박 출고일자로 잡힌 에어·긴급 품목은 없습니다.")
      : `입고된 에어·긴급 품목 ${c.in}건은 에어 출고일로 출고해야 합니다.`,
    conf: (CG.lastConf || []).map((x) => ({ st: confState(x), date: dayLabel(x.date), raw: x.raw, unsure: x.unsure, cd: x.cd, nm: x.nm, maker: x.maker, remain: x.remain, need: x.need, noIn: x.noIn })),
    confWhat: hasOut ? "입고·출고" : "입고", confCut: dayLabel(confCut()), hasConf: CG.conf.size > 0,
    bad: hasOut && c.sea > 0, sumRows, groups: groups.filter((g) => g.rows.length), need,
  };
}
const stamp = () => { const d = new Date(); return `${pad2(d.getMonth() + 1)}${pad2(d.getDate())}`; };
const ST_LAB = { sea: "선박으로만 출고", inOnly: "입고됨·출고 안 됨", in: "입고됨 → 에어 출고", noIn: "입고 안 됨" };
const ST_CLR = { sea: ["B91C1C", "FDECEC"], inOnly: ["B45309", "FEF6E7"], in: ["1D4ED8", "EAF1FE"], noIn: ["4B5563", "F3F4F6"] };   // [상태 글자색, 상태 칸 연한 배경] — 줄 배경은 흰색
function reportCols(D) {
  const cols = [["No", 5], ["상태", 17], ["ITEM CD", 15], ["품명", 30], ["에어", 26]];
  if (D.hasIn) cols.push(["입고 내역 (입고일자 수량 / 수주번호)", 32]);
  if (D.hasOut) cols.push(["출고 내역 (구분 날짜 수량 / 파렛트 / 주문번호)", 40]);
  return cols;
}
const reportRows = (D) => D.groups.flatMap((g) => g.rows);
const colVals = (D, r, i) => [i + 1, ST_LAB[r.st] || r.st, r.cd + (r.own ? "\n" + r.own : ""), r.nm, r.req + (r.rm ? "\n" + r.rm : ""), ...(D.hasIn ? [r.inb] : []), ...(D.hasOut ? [r.out] : [])];
function downloadXlsx() {
  const D = reportData(), cols = reportCols(D), W = cols.length;
  const thin = { style: "thin", color: { rgb: "C9CED6" } }, border = { top: thin, bottom: thin, left: thin, right: thin };
  const F = (o = {}) => Object.assign({ name: "맑은 고딕", sz: 10, color: { rgb: "1F2937" } }, o);
  const aoa = [], sty = [], merges = [], hts = [];
  const add = (vals, st, merge, h) => { const r = aoa.length; aoa.push(vals); sty.push(st); if (merge) merges.push({ s: { r, c: 0 }, e: { r, c: W - 1 } }); if (h) hts[r] = { hpt: h }; };
  add([D.title], () => ({ font: F({ sz: 16, bold: true }) }), true, 28);
  D.info.forEach(([k, v]) => add([`${k} :  ${v}`], () => ({ font: F({ color: { rgb: "4B5563" } }) }), true));
  add([]);
  add([D.headline], () => ({ font: F({ sz: 12, bold: true, color: { rgb: D.bad ? "B91C1C" : "1E3A8A" } }) }), true, 22);
  add([]);
  add(["1. 점검 결과 요약"], () => ({ font: F({ sz: 12, bold: true }) }), true, 20);
  D.sumRows.forEach(([k, v], i) => add([k, "", "", v], (c) => c > 3 ? null : ({ border, font: F({ bold: c === 3 || i === 0, color: { rgb: c === 3 && /조치/.test(k) && v ? "B91C1C" : "1F2937" } }),
    fill: { fgColor: { rgb: i === 0 ? "F3F4F6" : "FFFFFF" } }, alignment: { horizontal: c === 3 ? "center" : "left", vertical: "center" } })));
  const sr0 = aoa.length - D.sumRows.length; D.sumRows.forEach((_, i) => merges.push({ s: { r: sr0 + i, c: 0 }, e: { r: sr0 + i, c: 2 } }));
  add([]);
  add([`2. 조치 필요 품목${D.need ? ` (${D.need}건)` : ""}`], () => ({ font: F({ sz: 12, bold: true }) }), true, 20);
  const RR = reportRows(D);
  if (!RR.length) add(["조치가 필요한 품목이 없습니다."], () => ({ font: F({ color: { rgb: "166534" } }) }), true);
  else {
    const med = { style: "medium", color: { rgb: "111827" } }, dark = { style: "thin", color: { rgb: "6B7280" } }, bd = { top: dark, bottom: dark, left: dark, right: dark };
    add(cols.map((c) => c[0]), () => ({ border: { top: med, bottom: med, left: dark, right: dark }, font: F({ bold: true, sz: 10, color: { rgb: "FFFFFF" } }), fill: { fgColor: { rgb: "1F2937" } }, alignment: { horizontal: "center", vertical: "center", wrapText: true } }), false, 30);
    RR.forEach((r, i) => {
      const [sc, bg] = ST_CLR[r.st] || ["6B7280", "FFFFFF"];
      add(colVals(D, r, i), (c) => ({ border: bd,
        font: F(c === 1 ? { bold: true, color: { rgb: sc } } : c === 2 ? { bold: true, sz: 11 } : c === cols.length - 1 && D.hasOut && r.st === "sea" ? { bold: true, color: { rgb: "B91C1C" } } : {}),
        fill: { fgColor: { rgb: c === 1 ? bg : "FFFFFF" } }, alignment: { vertical: "center", wrapText: true, horizontal: c <= 1 ? "center" : "left" } }), false, 36);
    });
  }
  D.groups.forEach((g) => add([`· ${ST_LAB[g.st]} → ${g.todo}`], () => ({ font: F({ bold: true, color: { rgb: (ST_CLR[g.st] || ["374151"])[0] } }) }), true));
  add([]);
  let sec = 3;
  if (D.hasConf) {
    add([`${sec++}. 컨펌 날짜가 있는데 ${D.confWhat} 안 된 자재 (${D.conf.length}건, 기준일 ${D.confCut})`], () => ({ font: F({ sz: 12, bold: true }) }), true, 20);
    if (!D.conf.length) add(["해당 자재가 없습니다."], () => ({ font: F({ color: { rgb: "166534" } }) }), true);
    else {
      const ch = ["No", "상태", "ITEM CD", "품명", "Maker", "컨펌", "NEED ETD"].slice(0, W);
      const dark = { style: "thin", color: { rgb: "6B7280" } }, bd = { top: dark, bottom: dark, left: dark, right: dark };
      add(ch, () => ({ border: bd, font: F({ bold: true, color: { rgb: "FFFFFF" } }), fill: { fgColor: { rgb: "1F2937" } }, alignment: { horizontal: "center", vertical: "center" } }), false, 24);
      D.conf.forEach((x, i) => add([i + 1, x.st, x.cd, x.nm, x.maker, x.date + (x.unsure ? " (미확정)" : ""), x.need].slice(0, W), (c) => ({ border: bd,
        font: F(c === 1 ? { bold: true, color: { rgb: x.noIn ? "B91C1C" : "B45309" } } : c === 2 ? { bold: true } : {}), fill: { fgColor: { rgb: c === 1 ? (x.noIn ? "FDECEC" : "FEF6E7") : "FFFFFF" } },
        alignment: { vertical: "center", wrapText: true, horizontal: c <= 1 ? "center" : "left" } }), false, 22));
    }
    add([]);
  }
  add([`${sec}. 재발 방지`], () => ({ font: F({ sz: 12, bold: true }) }), true, 20);
  ["입고 후: 입고 파일로 에어·긴급 품목을 확인하고, 출고를 잡을 때 에어 출고일로 처리", "출고를 잡은 직후, 실물 출하 전: 출고 파일로 선박 출고일자에 잡힌 에어 품목이 없는지 확인"]
    .forEach((t) => add([`· ${t}`], () => ({ font: F({ color: { rgb: "374151" } }) }), true));
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  for (let R = 0; R < aoa.length; R++) { if (!sty[R]) continue; for (let C = 0; C < W; C++) {
    const st = sty[R](C); if (!st) continue; const a = XLSX.utils.encode_cell({ r: R, c: C });
    if (!ws[a]) { if (!st.border && C > 0) continue; ws[a] = { v: "", t: "s" }; } ws[a].s = st;
  } }
  ws["!cols"] = cols.map((c) => ({ wch: c[1] })); ws["!merges"] = merges; ws["!rows"] = hts;
  ws["!margins"] = { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.2, footer: 0.2 };
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "출고 점검 보고");
  download(new Blob([XLSX.write(wb, { type: "array", bookType: "xlsx" })], { type: "application/octet-stream" }), `${stamp()} 출고 점검 보고.xlsx`);
}
function downloadDoc() {
  const D = reportData(), cols = reportCols(D);
  const br = (v) => esc(String(v)).replace(/\n/g, "<br>");
  const sub = (v) => { const [a, ...b] = String(v).split("\n"); return esc(a) + (b.length ? `<br><span class=g>${b.map(esc).join("<br>")}</span>` : ""); };
  const RR = reportRows(D);
  const groups = !RR.length ? "" : `<table class="t"><tr>${cols.map((c, i) => `<th${i === 0 ? ' width=28' : i === 1 ? ' width=96' : i === 2 ? ' width=96' : ""}>${esc(c[0])}</th>`).join("")}</tr>` +
    RR.map((r, i) => { const [sc, bg] = ST_CLR[r.st] || ["6B7280", "FFFFFF"], v = colVals(D, r, i);
      return `<tr>` + v.map((x, c) => c === 0 ? `<td class=c>${x}</td>`
        : c === 1 ? `<td class=st style="background:#${bg};color:#${sc}">${esc(x)}</td>`
        : c === 2 ? `<td class=cd><b>${sub(x).replace("<br>", "</b><br>").replace(/^/, "")}</b></td>`
        : c === 4 ? `<td>${sub(x)}</td>`
        : `<td${c === v.length - 1 && D.hasOut && r.st === "sea" ? ' class=red' : ""}>${br(x)}</td>`).join("") + "</tr>"; }).join("") + "</table>";
  const html = `<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40"><head><meta charset="utf-8"><title>${esc(D.title)}</title>
<!--[if gte mso 9]><xml><w:WordDocument><w:View>Print</w:View><w:Zoom>100</w:Zoom></w:WordDocument></xml><![endif]-->
<style>@page Section1{size:841.9pt 595.3pt;mso-page-orientation:landscape;margin:36pt 36pt}div.Section1{page:Section1}
body{font-family:"맑은 고딕","Malgun Gothic",sans-serif;font-size:10pt;color:#1F2937}
h1{font-size:18pt;margin:0 0 4pt;border-bottom:2pt solid #1F2937;padding-bottom:4pt}h2{font-size:12pt;margin:14pt 0 6pt}
table.m td{padding:1pt 10pt 1pt 0;font-size:10pt}table.m td.k{color:#6B7280;font-weight:bold}
.hl{font-size:12pt;font-weight:bold;padding:7pt 10pt;margin:10pt 0;border-left:4pt solid ${D.bad ? "#DC2626" : "#2563EB"};background:${D.bad ? "#FEF2F2" : "#EFF6FF"};color:${D.bad ? "#991B1B" : "#1E3A8A"}}
table.s{border-collapse:collapse}table.s td{border:1px solid #C9CED6;padding:3pt 10pt;font-size:10pt}table.s td.n{text-align:center;font-weight:bold;width:50pt}table.s tr.h td{background:#F3F4F6;font-weight:bold}
.gh{font-weight:bold;padding:4pt 8pt;margin:10pt 0 0}.gh.red{background:#FEE2E2;color:#B91C1C}.gh.blue{background:#DBEAFE;color:#1E40AF}
table.t{border-collapse:collapse;width:100%;border:1.5pt solid #111827}table.t th,table.t td{border:1px solid #6B7280;padding:6pt 6pt;font-size:10pt;vertical-align:middle}
table.t th{background:#1F2937;color:#fff;font-weight:bold;padding:7pt 6pt}td.c{text-align:center}td.st{font-weight:bold;text-align:center;white-space:nowrap}td.cd{white-space:nowrap;font-size:10.5pt}td.red{color:#B91C1C;font-weight:bold}.g{color:#6B7280;font-size:8.5pt}ul{margin:4pt 0;padding-left:16pt}li{margin:2pt 0}</style></head>
<body><div class="Section1"><h1>${esc(D.title)}</h1>
<table class="m">${D.info.map(([k, v]) => `<tr><td class="k">${esc(k)}</td><td>${esc(v)}</td></tr>`).join("")}</table>
<p class="hl">${esc(D.headline)}</p>
<h2>1. 점검 결과 요약</h2>
<table class="s">${D.sumRows.map(([k, v], i) => `<tr${i === 0 ? ' class="h"' : ""}><td>${esc(k)}</td><td class="n"${/조치/.test(k) && v ? ' style="color:#B91C1C"' : ""}>${v}</td></tr>`).join("")}</table>
<h2>2. 조치 필요 품목${D.need ? ` (${D.need}건)` : ""}</h2>${groups ? groups + `<ul>${D.groups.map((g) => `<li style="color:#${ST_CLR[g.st][0]};font-weight:bold">${esc(ST_LAB[g.st])} → ${esc(g.todo)}</li>`).join("")}</ul>` : "<p>조치가 필요한 품목이 없습니다.</p>"}
${D.hasConf ? `<h2>3. 컨펌 날짜가 있는데 ${esc(D.confWhat)} 안 된 자재 (${D.conf.length}건, 기준일 ${esc(D.confCut)})</h2>` + (D.conf.length
  ? `<table class="t"><tr><th width=28>No</th><th width=96>상태</th><th width=96>ITEM CD</th><th>품명</th><th>Maker</th><th>컨펌</th><th>NEED ETD</th></tr>${D.conf.map((x, i) => `<tr><td class=c>${i + 1}</td><td class=st style="background:#${x.noIn ? "FDECEC" : "FEF6E7"};color:#${x.noIn ? "B91C1C" : "B45309"}">${esc(x.st)}</td><td class=cd><b>${esc(x.cd)}</b></td><td>${esc(x.nm)}</td><td>${esc(x.maker)}</td><td><b>${esc(x.date)}</b>${x.unsure ? "<br><span class=g>수량·일정 미확정</span>" : ""}</td><td>${esc(x.need)}</td></tr>`).join("")}</table>`
  : "<p>해당 자재가 없습니다.</p>") : ""}
<h2>${D.hasConf ? 4 : 3}. 재발 방지</h2><ul><li>입고 후: 입고 파일로 에어·긴급 품목을 확인하고, 출고를 잡을 때 에어 출고일로 처리</li><li>출고를 잡은 직후, 실물 출하 전: 출고 파일로 선박 출고일자에 잡힌 에어 품목이 없는지 확인</li></ul>
</div></body></html>`;
  download(new Blob(["﻿" + html], { type: "application/msword" }), `${stamp()} 출고 점검 보고.doc`);
}
