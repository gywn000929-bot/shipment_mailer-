/* 출고 점검: 전산 출고 내역(.xls) × 에어·긴급 품목 → 에어로 나가야 할 품목이 선박 출고일자로 잡혔는지 확인
   (2026-12 실제 사고: 긴급 에어 자재가 선박 일자로 전산 처리되고 실물도 선박으로 나감)
   - 출고 파일: 품목코드·출고일자 머리줄이 있는 시트. 품목은 "거래처 품목코드"(M010-…)로 맞추고 없으면 품목코드.
   - 에어 품목: 주간 리스트·REMAIN·긴급 리스트 엑셀의 에어 시트(Purchase request/Remain > 0),
                어느 시트든 NEED ETD 가 URGENT 이거나 REMARK 에 AIR 가 있는 줄, 붙여 넣은 글의 품목코드.
   - 출고일자별로 에어/선박을 고른다(기본: 줄이 가장 많은 날 = 선박, 나머지 = 에어). */
"use strict";
const CG = { out: [], outFile: "", air: new Map(), airFiles: [], mode: {} };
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
    const rm = /\bAIR\b|shipped|sea/i.test(line) ? line.replace(/\s+/g, " ").trim().slice(0, 140) : "";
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
  const res = [];
  for (const [k, it] of CG.air) {
    const rows = (by.get(k) || []).slice().sort((a, b) => a.day.localeCompare(b.day));
    const air = rows.filter((r) => CG.mode[r.day] === "air"), sea = rows.filter((r) => CG.mode[r.day] === "sea");
    const st = !rows.length ? "none" : !air.length ? "sea" : sea.length ? "mix" : "air";
    res.push({ it, rows, st, nm: it.nm || (rows[0] && rows[0].nm) || "" });
  }
  const ord = { sea: 0, mix: 1, air: 2, none: 3 };
  return res.sort((a, b) => ord[a.st] - ord[b.st] || a.it.cd.localeCompare(b.it.cd));
}
const ST = { sea: ["🚨 선박으로만 출고", "bad"], mix: ["⚠ 에어·선박 나눠 출고", "mid"], air: ["✅ 에어로 출고", "good"], none: ["출고 내역 없음", "nil"] };
function render() {
  const box = $("cgResult");
  if (!CG.out.length || !CG.air.size) {
    box.innerHTML = `<div class="hint">${!CG.out.length ? "① 출고 파일을 넣어 주세요." : ""} ${!CG.air.size ? "② 에어·긴급 품목(리스트 엑셀 또는 붙여 넣기)을 넣어 주세요." : ""}</div>`;
    $("btnCgCopy").disabled = true; return;
  }
  renderDays();
  const res = check(), c = { sea: 0, mix: 0, air: 0, none: 0 }; res.forEach((r) => c[r.st]++);
  const showNone = $("cgShowNone").checked;
  const sum = c.sea || c.mix
    ? `<div class="sumBad">🚨 에어로 나가야 할 품목 중 <b>${c.sea}건은 선박 출고일자로만</b>, <b>${c.mix}건은 에어·선박에 나눠</b> 잡혀 있습니다. 전산 출고일자와 실물(파렛트)을 바로 확인하세요.</div>`
    : `<div class="sumOk">✅ 에어·긴급 품목 중 선박 출고일자로 잡힌 것은 없습니다.</div>`;
  const counts = `<div class="hint">에어·긴급 품목 ${res.length}건 — 🚨 ${c.sea} · ⚠ ${c.mix} · ✅ ${c.air} · 출고 없음 ${c.none}</div>`;
  const rowsHtml = res.filter((r) => showNone || r.st !== "none").map((r) => {
    const [lab, cls] = ST[r.st];
    const outs = r.rows.map((o) => `<div class="o ${CG.mode[o.day]}">${CG.mode[o.day] === "sea" ? "🚢" : "✈"} ${dayLabel(o.day)} · ${fmtNum(o.qty) || 0}${esc(o.unit ? " " + o.unit : "")}${o.plt ? " · PLT " + esc(o.plt) : ""}${o.ord ? ` <span class="hint">${esc(o.ord)}</span>` : ""}</div>`).join("") || `<span class="hint">이 출고 파일에 없음</span>`;
    const why = [...r.it.why].join(", ") + (r.it.qty ? ` · 에어 ${fmtNum(r.it.qty)}` : "") + (r.it.need ? ` · NEED ETD ${esc(r.it.need)}` : "");
    const rm = [...r.it.remark].map((x) => `<div class="rm">${esc(x)}</div>`).join("");
    return `<tr class="${cls}"><td class="st">${lab}</td><td><b>${esc(r.it.cd)}</b>${r.rows[0] && r.rows[0].own ? `<div class="hint">${esc(r.rows[0].own)}</div>` : ""}</td><td>${esc(r.nm)}</td><td>${why}${rm}</td><td>${outs}</td></tr>`;
  }).join("");
  box.innerHTML = sum + counts + `<div class="tw"><table class="cgTbl"><thead><tr><th>상태</th><th>ITEM CD</th><th>품명</th><th>에어 근거</th><th>출고 내역 (출고일자 · 수량 · 파렛트 · 주문번호)</th></tr></thead><tbody>${rowsHtml}</tbody></table></div>`;
  $("btnCgCopy").disabled = false;
  CG.last = res;
}
function copyText() {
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
      if (!rows) { toast(`${f.name}: 출고 내역(품목코드·출고일자) 표를 못 찾았습니다.`); continue; }
      CG.out = rows; CG.outFile = f.name; defaultModes();
      $("cgOutName").textContent = `${f.name} — ${rows.length}줄`; $("dropOut").classList.add("has");
    } catch (e) { toast(`${f.name}: 읽기 오류 — ${e.message}`); }
  }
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
    for (const f of files) { try { const wb = await readWb(f); if (readOut(wb)) { await onOutFiles([f]); continue; } CG.airWbs.push([wb, f.name]); } catch (e) { toast(`${f.name}: 읽기 오류 — ${e.message}`); } }
    applyAir();
  });
  $("cgPaste").addEventListener("input", applyAir);
  $("cgDays").addEventListener("click", (e) => { const b = e.target.closest("button[data-d]"); if (!b) return; CG.mode[b.dataset.d] = b.dataset.m; render(); });
  $("cgShowNone").addEventListener("change", render);
  $("btnCgCopy").addEventListener("click", copyText);
  $("btnCgClear").addEventListener("click", () => { CG.out = []; CG.mode = {}; CG.airWbs = []; $("cgPaste").value = ""; $("cgOutName").textContent = "아직 없음"; $("dropOut").classList.remove("has"); $("cgDays").innerHTML = ""; applyAir(); });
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
