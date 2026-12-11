/* 출고 점검: 전산 출고 내역(.xls) × 에어·긴급 품목 → 에어로 나가야 할 품목이 선박 출고일자로 잡혔는지 확인
   (2026-12 실제 사고: 긴급 에어 자재가 선박 일자로 전산 처리되고 실물도 선박으로 나감)
   - 출고 파일: 품목코드·출고일자 머리줄이 있는 시트. 품목은 "거래처 품목코드"(M010-…)로 맞추고 없으면 품목코드.
   - 에어 품목: 주간 리스트·REMAIN·긴급 리스트 엑셀의 에어 시트(Purchase request/Remain > 0),
                어느 시트든 NEED ETD 가 URGENT 이거나 REMARK 에 AIR 가 있는 줄, 붙여 넣은 글의 품목코드.
   - 출고일자별로 에어/선박을 고른다(기본: 줄이 가장 많은 날 = 선박, 나머지 = 에어). */
"use strict";
const CG = { out: [], outFile: "", inb: [], inbFile: "", air: new Map(), airFiles: [], mode: {} };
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
function readAirWb(wb, fname) {
  let n = 0;
  for (const sn of wb.SheetNames) {
    const rows = sheetRows(wb, sn);
    const [h, hd] = headerAt(rows, (hd) => hd.includes("ITEMCD"));
    if (h < 0) continue;
    const ix = (...names) => { for (const nm of names) { const i = hd.indexOf(upk(nm)); if (i >= 0) return i; } return -1; };
    const cCd = hd.indexOf("ITEMCD"), cNm = ix("Part Name", "ITEM NM", "ITEMNM"), cPr = ix("Purchase request"), cRem = ix("Remain"),
      cNeed = ix("NEED ETD"), cRm = ix("REMARK");
    const airSheet = /air|에어/i.test(sn) || cPr >= 0 || cRem >= 0;
    for (const r of rows.slice(h + 1)) {
      if (!r) continue;
      const cd = clean(r[cCd]); if (!/^[A-Z]\d{3}-?\d{3,7}/i.test(cd)) continue;
      const need = cNeed >= 0 ? clean(r[cNeed]) : "", rm = cRm >= 0 ? clean(r[cRm]) : "";
      const q = cRem >= 0 ? toNum(r[cRem]) : cPr >= 0 ? toNum(r[cPr]) : 0;
      const urgent = /URGENT/i.test(need), byAir = /\bAIR\b/i.test(rm);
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
  const ord = { sea: 0, mix: 1, inOnly: 2, in: 3, noIn: 4, air: 5, none: 6 };
  return res.sort((a, b) => ord[a.st] - ord[b.st] || a.it.cd.localeCompare(b.it.cd));
}
const ST = { sea: ["🚨 선박으로만 출고", "bad"], mix: ["⚠ 에어·선박 나눠 출고", "mid"], air: ["✅ 에어로 출고", "good"], none: ["출고 내역 없음", "nil"],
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
    : c.sea || c.mix
    ? `<div class="sumBad">🚨 에어로 나가야 할 품목 중 <b>${c.sea}건은 선박 출고일자로만</b>, <b>${c.mix}건은 에어·선박에 나눠</b> 잡혀 있습니다. 전산 출고일자와 실물(파렛트)을 바로 확인하세요.</div>`
    : `<div class="sumOk">✅ 에어·긴급 품목 중 선박 출고일자로 잡힌 것은 없습니다.</div>`;
  const counts = hasOut ? `<div class="hint">에어·긴급 품목 ${res.length}건 — 🚨 ${c.sea} · ⚠ ${c.mix} · ✅ ${c.air}${hasIn ? ` · 입고됨·출고 안 됨 ${c.inOnly}` : ""} · 출고 없음 ${c.none}</div>`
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
  $("btnCgCopy").disabled = $("btnCgXlsx").disabled = $("btnCgDoc").disabled = false;
  CG.last = res;
}
function copyText() {
  if (!CG.out.length) {
    const res = (CG.last || []).filter((r) => r.st === "in");
    const t = [`[출고 점검 · 입고 기준] 입고된 에어·긴급 품목 ${res.length}건 → 에어 출고일로 출고`, ...res.map((r) => `${r.it.cd}\t${r.nm}\t입고 ${inTxt(r).join(" / ")}`)].join("\n");
    return (navigator.clipboard ? navigator.clipboard.writeText(t) : Promise.reject()).then(() => toast("복사했습니다."), () => { prompt("아래 내용을 복사하세요", t); });
  }
  const res = (CG.last || []).filter((r) => r.st === "sea" || r.st === "mix");
  const lines = [`[출고 점검] 에어·긴급 품목 중 선박 출고일자로 잡힌 품목 ${res.length}건`];
  for (const r of res) lines.push(`${r.st === "sea" ? "선박으로만" : "에어·선박 나눔"}\t${r.it.cd}\t${r.nm}\t` + r.rows.map((o) => `${CG.mode[o.day] === "sea" ? "선박" : "에어"} ${dayLabel(o.day)} ${fmtNum(o.qty) || 0}${o.plt ? " PLT " + o.plt : ""}`).join(" / "));
  const t = lines.join("\n");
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
  CG.air = new Map(); CG.airFiles = [];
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
const ST_TXT = { sea: "선박으로만 출고", mix: "에어·선박 나눠 출고", air: "에어로 출고", none: "출고 내역 없음", inOnly: "입고됨·출고 안 됨", in: "입고됨 → 에어 출고일로", noIn: "입고 안 됨" };
function reportData() {
  const res = (CG.last || []).filter((r) => $("cgShowNone").checked || !["none", "noIn"].includes(r.st));
  const c = { sea: 0, mix: 0, air: 0, none: 0, inOnly: 0, in: 0, noIn: 0 }; (CG.last || []).forEach((r) => c[r.st]++);
  const now = new Date(), days = Object.keys(CG.mode).sort();
  const cnt = {}; CG.out.forEach((r) => { cnt[r.day] = (cnt[r.day] || 0) + 1; });
  const outTxt = (r) => r.rows.map((o) => `${CG.mode[o.day] === "sea" ? "선박" : "에어"} ${dayLabel(o.day)} ${fmtNum(o.qty) || 0}${o.unit ? " " + o.unit : ""}${o.plt ? " / PLT " + o.plt : ""}${o.ord ? " / " + o.ord : ""}`).join("\n") || "이 출고 파일에 없음";
  const whyTxt = (r) => [[...r.it.why].join(", ") + (r.it.qty ? ` · 에어 ${fmtNum(r.it.qty)}` : "") + (r.it.need ? ` · NEED ETD ${r.it.need}` : ""), ...r.it.remark].join("\n");
  return {
    hasOut: CG.out.length > 0, hasIn: CG.inb.length > 0, inFile: CG.inbFile,
    title: CG.out.length ? "출고 점검 결과 보고" : "출고 점검 결과 보고 (입고 기준)", date: `${fmtDate(now)} ${pad2(now.getHours())}:${pad2(now.getMinutes())}`, file: CG.outFile,
    summary: !CG.out.length ? `입고 기준: 에어·긴급 ${(CG.last || []).length}건 중 입고됨 ${c.in}건 → 에어 출고일로 출고, 입고 안 됨 ${c.noIn}건`
      : `에어·긴급 ${(CG.last || []).length}건 — 선박으로만 ${c.sea} · 나눠 출고 ${c.mix} · 에어 ${c.air}${CG.inb.length ? ` · 입고됨·출고 안 됨 ${c.inOnly}` : ""} · 출고 없음 ${c.none}`,
    days: days.map((d) => `${dayLabel(d)} ${CG.mode[d] === "sea" ? "선박" : "에어"} (${cnt[d]}줄)`).join(" · "),
    c, total: (CG.last || []).length,
    rows: res.map((r) => ({ st: r.st, stTxt: ST_TXT[r.st], cd: r.it.cd, own: (r.rows[0] && r.rows[0].own) || (r.ins[0] && r.ins[0].own) || "", nm: r.nm, why: whyTxt(r), inb: inTxt(r).join("\n") || "이 입고 파일에 없음", out: outTxt(r) })),
  };
}
const stamp = () => { const d = new Date(); return `${pad2(d.getMonth() + 1)}${pad2(d.getDate())}`; };
function reportCols(D) {
  const cols = [["No", 5, (r, i) => i + 1], ["상태", 18, (r) => r.stTxt], ["ITEM CD", 15, (r) => r.cd], ["자사 품목코드", 14, (r) => r.own], ["품명", 28, (r) => r.nm], ["에어 근거", 36, (r) => r.why]];
  if (D.hasIn) cols.push(["입고 내역 (입고일자 수량 / 수주번호)", 34, (r) => r.inb]);
  if (D.hasOut) cols.push(["출고 내역 (구분 날짜 수량 / 파렛트 / 주문번호)", 46, (r) => r.out]);
  cols.push(["조치 내용", 24, () => ""]);
  return cols;
}
const BAD = (st) => st === "sea" || st === "mix";
function reportInfo(D) {
  const a = [["점검 일시", D.date]];
  if (D.hasIn) a.push(["입고 파일", D.inFile]);
  if (D.hasOut) a.push(["출고 파일", D.file], ["출고일자 구분", D.days]);
  return a;
}
function downloadXlsx() {
  const D = reportData(); if (!D.rows.length) return toast("보고할 품목이 없습니다.");
  const thin = { style: "thin", color: { rgb: "BFC5CF" } }, border = { top: thin, bottom: thin, left: thin, right: thin };
  const font = (o = {}) => Object.assign({ name: "맑은 고딕", sz: 10 }, o);
  const fill = { sea: "FEE2E2", mix: "FEF3C7", air: "DCFCE7", none: "F3F4F6", inOnly: "DBEAFE", in: "DBEAFE", noIn: "F3F4F6" };
  const cols = reportCols(D), info = reportInfo(D), bad = D.c.sea || D.c.mix;
  const aoa = [[D.title], ...info.map(([k, v]) => [`${k}: ${v}`]), [`결과: ${D.summary}`], [], cols.map((c) => c[0])];
  const H = aoa.length - 1, SUMR = H - 2;
  D.rows.forEach((r, i) => aoa.push(cols.map((c) => c[2](r, i))));
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  for (let R = 0; R < aoa.length; R++) for (let C = 0; C < cols.length; C++) {
    const a = XLSX.utils.encode_cell({ r: R, c: C }); if (!ws[a]) { if (R < H) continue; ws[a] = { v: "", t: "s" }; }
    if (R === 0) ws[a].s = { font: font({ sz: 16, bold: true }) };
    else if (R < H) ws[a].s = { font: font({ bold: R === SUMR, color: { rgb: R === SUMR && bad ? "B91C1C" : "374151" } }) };
    else if (R === H) ws[a].s = { border, font: font({ bold: true, color: { rgb: "FFFFFF" } }), fill: { fgColor: { rgb: "1F2937" } }, alignment: { horizontal: "center", vertical: "center", wrapText: true } };
    else { const st = D.rows[R - H - 1].st; ws[a].s = { border, font: font({ bold: C === 1, color: { rgb: C === 1 && st === "sea" ? "B91C1C" : "111827" } }), fill: { fgColor: { rgb: fill[st] } }, alignment: { vertical: "top", wrapText: true, horizontal: C === 0 ? "center" : "left" } }; }
  }
  ws["!cols"] = cols.map((c) => ({ wch: c[1] }));
  ws["!merges"] = Array.from({ length: SUMR }, (_, i) => ({ s: { r: i, c: 0 }, e: { r: i, c: cols.length - 1 } })).concat([{ s: { r: SUMR, c: 0 }, e: { r: SUMR, c: cols.length - 1 } }]);
  ws["!rows"] = [{ hpt: 26 }];
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "출고 점검");
  download(new Blob([XLSX.write(wb, { type: "array", bookType: "xlsx" })], { type: "application/octet-stream" }), `${stamp()} 출고 점검 보고.xlsx`);
}
function downloadDoc() {
  const D = reportData(); if (!D.rows.length) return toast("보고할 품목이 없습니다.");
  const bg = { sea: "#FEE2E2", mix: "#FEF3C7", air: "#DCFCE7", none: "#F3F4F6", inOnly: "#DBEAFE", in: "#DBEAFE", noIn: "#F3F4F6" };
  const br = (v) => esc(String(v)).replace(/\n/g, "<br>");
  const bad = D.c.sea || D.c.mix, cols = reportCols(D);
  const box = bad ? ["#FCA5A5", "#FEF2F2", "#991B1B"] : D.hasOut ? ["#86EFAC", "#F0FDF4", "#166534"] : ["#93C5FD", "#EFF6FF", "#1E40AF"];
  const trs = D.rows.map((r, i) => `<tr style="background:${bg[r.st]}">` + cols.map((c, ci) => {
    if (ci === 1) return `<td><b${r.st === "sea" ? ' style="color:#B91C1C"' : ""}>${esc(r.stTxt)}</b></td>`;
    if (ci === 2) return `<td><b>${esc(r.cd)}</b>${r.own ? `<br><span style="color:#6B7280">${esc(r.own)}</span>` : ""}</td>`;
    if (ci === 3) return "";
    return `<td${ci === 0 ? " align=center" : ""}>${br(c[2](r, i))}</td>`;
  }).join("") + "</tr>").join("");
  const ths = cols.map((c, ci) => (ci === 3 ? "" : `<th>${esc(ci === 2 ? "ITEM CD" : c[0])}</th>`)).join("");
  const html = `<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40"><head><meta charset="utf-8"><title>${esc(D.title)}</title>
<!--[if gte mso 9]><xml><w:WordDocument><w:View>Print</w:View><w:Zoom>100</w:Zoom></w:WordDocument></xml><![endif]-->
<style>@page Section1{size:841.9pt 595.3pt;mso-page-orientation:landscape;margin:40pt 36pt}div.Section1{page:Section1}
body{font-family:"맑은 고딕","Malgun Gothic",sans-serif;font-size:10pt}h1{font-size:16pt;margin:0 0 8pt}
table.m td{padding:2pt 6pt;font-size:10pt}table.t{border-collapse:collapse;width:100%}table.t th,table.t td{border:1px solid #BFC5CF;padding:4pt 5pt;font-size:9pt;vertical-align:top}
table.t th{background:#1F2937;color:#fff}.sum{border:1.5pt solid ${box[0]};background:${box[1]};color:${box[2]};padding:6pt 8pt;margin:8pt 0}</style></head>
<body><div class="Section1"><h1>${esc(D.title)}</h1>
<table class="m">${reportInfo(D).map(([k, v]) => `<tr><td><b>${esc(k)}</b></td><td>${esc(v)}</td></tr>`).join("")}</table>
<p class="sum"><b>${esc(D.summary)}</b></p>
<table class="t"><tr>${ths}</tr>${trs}</table>
</div></body></html>`;
  download(new Blob(["﻿" + html], { type: "application/msword" }), `${stamp()} 출고 점검 보고.doc`);
}
