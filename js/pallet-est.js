/* 이번 주 파렛트 예상 (pallet.html 맨 위 칸, 남효주 화면에만)
   이번 주 「선박 및 에어리스트」의 첫 ETD 품목이 모두 온다고 보고, 업체별로 몇 파렛트쯤일지 대략 계산한다.
   - 이전 파렛트 수: 「파렛트 갯수 기입 양식」의 주별 시트 + 이 화면에 적은 주. 이 PC 브라우저에만 저장(저장소·서버로 보내지 않음)
   - 이전 물량: weeklist/history 의 주별 리스트. 리스트를 넣을 때마다 그 주 물량도 이 PC에 기억
   계산 (2026-12-28, 12월 3주치로 견줘 보고 정함. 수량만 쓰면 품목마다 크기가 달라 오차가 두 배였음)
     ① 파렛트 수와 리스트가 둘 다 있는 주가 있으면: 품목 1개당 파렛트 × 이번 주 품목 수
     ② 파렛트 기록만 있으면: 최근 8번의 가운데 값 × (이번 주 품목 수 ÷ 다른 주 평균, 0.5~2배까지)
     범위의 다른 끝은 품목 수와 수량을 섞은 값(√(품목 수 × 수량))으로 같은 계산을 한 것
   단위: 최근 3번에 많이 쓴 단위(파렛트·롤)를 따른다. 40B = 1 P/T, 숫자 없는 B = 0.25 P/T (양식 20261221 시트에 적은 값). 롤(R)은 따로 센다.
   예상은 표시만 한다. 실제 수량 칸에 넣으면 다음 예상이 예상값을 배우게 되므로 넣지 않는다. */
"use strict";
const PE_HIST = "pallet_hist_v1", PE_VOL = "pallet_vol_v1";
const PE_BOX = 40, PE_B = 0.25, PE_LAST = 8;
const PE_ROLLQTY = { "대아산업": 1000 };   // 1롤 = 1,000 (리스트 35,000 ↔ 양식 35R)
// 리스트의 거래처명 · 양식의 업체명 → 같은 이름. 위에서부터 먼저 맞는 것 (번영하이테크 → 하이테크 → 이테크 순서가 중요)
const PE_NAMES = [[/반도.*김해|김해반도/, "반도기전 김해"], [/반도.*진영|진영반도/, "반도기전 진영"], [/태양단자/, "태양단자"], [/태양기전/, "태양기전"], [/한국단자|^KET/, "KET"], [/연호/, "연호"], [/대일/, "대일-CST"],
  [/번영/, "번영하이테크"], [/하이테크/, "하이테크"], [/이테크/, "이테크"], [/위성/, "위성단자"], [/대아산업/, "대아산업"], [/성우/, "성우실업"], [/필룩스/, "필룩스"], [/멕텍|^MEC|엠이시/, "엠이시시스텍"], [/정우/, "정우 RTI"],
  [/보성/, "보성"], [/부천/, "부천공업"], [/삼풍/, "삼풍"], [/삼화/, "삼화전자공업"], [/상아/, "상아 TRADING"], [/세일/, "세일테크"], [/에코로아/, "에코로아"], [/엔에이치티|^NHT/, "엔에이치티"], [/태진/, "태진"], [/한림/, "한림"], [/행성사|런너/, "행성사"],
  [/제이에스티|^JST/, "JST"], [/더콘/, "더콘"], [/비아이티|^BIT/, "BIT"], [/^SL|에스엘/, "SL"], [/티에스이|^TSE/, "TSE"], [/경신/, "경신"], [/기성/, "기성전선"], [/뉴콘/, "뉴콘"], [/대성/, "대성테크"], [/명보/, "명보케이블"], [/ASIREL|ASRIEL|아스리엘/, "ASIREL"]];
function peName(v) {
  const s = clean(v).split(" / ")[0].replace(/\[[^\]]*\]|\(주\)|주식회사|㈜/g, "").trim(), k = s.replace(/\s+/g, "").toUpperCase();
  const m = PE_NAMES.find(([re]) => re.test(k)); return m ? m[1] : s;
}
/* 양식 칸 → {p: 파렛트, r: 롤}. "3" "0.5 P/T" "약 2 P/T" "8B" "B" "1&8B" "1(37B)" "13R" "4 Roll". 못 읽으면 null */
function peCell(v) {
  let s = clean(v).toUpperCase().replace(/\s+|약/g, "").replace(/ROLL/g, "R").replace(/P\/?T|PLT/g, "").replace(/^(\d+(?:\.\d+)?)\(.*\)$/, "$1");
  if (!s) return null;
  const o = { p: 0, r: 0 };
  for (const x of s.split(/[&+]/)) {
    const m = x.match(/^(\d+(?:\.\d+)?)?([BR]?)$/); if (!m || !x || (m[1] == null && m[2] !== "B")) return null;
    const n = Number(m[1]); if (m[2] === "R") o.r += n; else o.p += m[2] === "B" ? (m[1] == null ? PE_B : n / PE_BOX) : n;
  }
  return o.p || o.r ? o : null;
}
const peSum = (cells) => { let o = null; for (const c of cells) { const x = peCell(c); if (x) { o = o || { p: 0, r: 0 }; o.p += x.p; o.r += x.r; } } return o; };
/* 양식 파일의 모든 주 → { "20261221": { "연호": {p,r} } } */
function peReadForm(wb) {
  const out = {};
  for (const sn of wb.SheetNames) {
    const rows = sheetRows(wb, sn), h = rows.slice(0, 5).findIndex((r) => r && hkP(r[0]) === "VENDER"); if (h < 0) continue;
    const d8 = [sn, ...rows.slice(0, h).flat()].map(clean).find((x) => /^20\d{6}$/.test(x)); if (!d8) continue;
    const wk = ymd(mondayOf(new Date(+d8.slice(0, 4), +d8.slice(4, 6) - 1, +d8.slice(6)))), W = {};
    for (const r of rows.slice(h + 1)) {
      const v = clean((r || [])[0]); if (!v || /^(TTL|전체|합계)$/i.test(v)) continue;
      const s = peSum(r.slice(1, 6)); if (s) W[peName(v)] = s;
    }
    if (Object.keys(W).length) out[wk] = W;
  }
  return out;
}
/* 주간 리스트 → { wk: 첫 ETD가 든 주, etd, v: { "연호": [품목 수, 수량] } } */
function peReadList(wb) {
  let best = null;
  for (const sn of wb.SheetNames) {
    const rows = sheetRows(wb, sn), h = rows.slice(0, 15).findIndex((r) => { const s = (r || []).map(hkP); return s.includes("ITEMCD") && s.includes("MAKER") && s.some((c) => c.startsWith("ETD")); });
    if (h >= 0 && (!best || rows.length > best.rows.length)) best = { rows, h };
  }
  if (!best) return null;
  const hd = best.rows[best.h].map(clean), H = hd.map(hkP), at = (...n) => H.findIndex((c) => n.includes(c));
  const etds = hd.map((c, i) => ({ c, i, d: /^ETD/i.test(c) ? WeekFile.etdDate(c) : null })).filter((x) => x.d).sort((a, b) => a.d - b.d); if (!etds.length) return null;
  const E = etds[0], cC = at("ITEMCD"), cM = at("MAKER"), cN = at("ITEMNM", "PARTNAME", "품명"), cV = H.findIndex((c) => c.startsWith("거래처명")), v = {};
  for (const r of best.rows.slice(best.h + 1)) {
    const cd = clean((r || [])[cC]), q = toNum((r || [])[E.i]); if (!cd || q <= 0) continue;
    let nm = cV >= 0 ? clean(r[cV]) : ""; if (/^(#.*|-?[\d.,]*)$/.test(nm)) nm = vendorFromTable(cd, r[cN], clean(r[cM])) || clean(r[cM]) || "업체 모름";   // 업체 칸이 비었거나 숫자·#N/A면 거래처 표로
    const k = peName(nm), a = v[k] || (v[k] = [0, 0]); a[0]++; a[1] += q;
  }
  return { wk: ymd(mondayOf(E.d)), etd: E.c, v };
}
const peMid = (a) => { const s = a.slice().sort((x, y) => x - y), n = s.length >> 1; return s.length % 2 ? s[n] : (s[n - 1] + s[n]) / 2; };
const peRound = (x, u) => (u === "r" ? Math.max(1, Math.round(x)) : x < 0.375 ? PE_B : Math.round(x * 2) / 2);
/* 한 업체 예상. hist: {주: {업체: {p,r}}}, vol: {주: {업체: [품목 수, 수량]}}. 예상하는 주와 그 뒤의 기록은 쓰지 않는다 */
function peCalc(name, now, wk, hist, vol) {
  if (PE_ROLLQTY[name]) { const n = peRound(now[1] / PE_ROLLQTY[name], "r"); return { u: "r", n, lo: n, hi: n, why: `1롤 = ${PE_ROLLQTY[name].toLocaleString("en-US")}` }; }
  const rec = Object.keys(hist).filter((w) => w < wk && hist[w][name]).sort().reverse().slice(0, PE_LAST).map((w) => ({ w, ...hist[w][name] }));
  if (!rec.length) return null;
  const last = rec.slice(0, 3), u = last.filter((x) => x.p > 0).length * 2 >= last.length ? "p" : "r", use = rec.filter((x) => x[u] > 0);
  const size = [(a) => a[0], (a) => Math.sqrt(a[0] * a[1])], sum = (a) => a.reduce((x, y) => x + y, 0);
  const pair = use.filter((x) => (vol[x.w] || {})[name]);
  let est, why;
  if (pair.length) {
    est = size.map((f) => sum(pair.map((x) => x[u])) / sum(pair.map((x) => f(vol[x.w][name]))) * f(now));
    why = `리스트와 견준 ${pair.length}주: 품목 ${sum(pair.map((x) => vol[x.w][name][0]))}개에 ${peWhy(sum(pair.map((x) => x[u])), u)}`;
  } else {
    const mid = peMid(use.map((x) => x[u])), oth = Object.keys(vol).filter((w) => w < wk && vol[w][name]).map((w) => vol[w][name]);
    est = size.map((f) => mid * (oth.length ? Math.max(0.5, Math.min(2, f(now) / (sum(oth.map(f)) / oth.length))) : 1));
    why = `최근 기록 ${use.length}번의 가운데 값 ${peWhy(mid, u)}` + (oth.length ? " × 물량 비교" : " (물량 비교 없음)");
  }
  const [a, b] = est.map((x) => peRound(x, u));
  return { u, n: a, lo: Math.min(a, b), hi: Math.max(a, b), why, few: use.length < 3 };
}

// ---------------------------------------------------------------- 화면
let PE = null;   // 지금 보고 있는 이번 주 리스트 { wk, etd, v, name }
const peWhy = (n, u) => (u === "r" ? `${round(n)}R` : n < PE_B ? `${Math.round(n * PE_BOX)}B` : `${round(n)} P/T`);
const peTxt = (n, u) => (u === "r" ? `${n}R` : n === PE_B ? "박스 (0.25)" : `${round(n)} P/T`);
function peHist() {   // 양식에서 읽은 기록 + 이 화면에 적은 주
  const h = {}, saved = store.get(PE_HIST, { weeks: {} }).weeks;
  for (const w in saved) h[w] = { ...saved[w] };
  for (const w in PW) for (const v in PW[w]) { const s = peSum(PW[w][v] || []); if (s) (h[w] || (h[w] = {}))[peName(v)] = s; }
  return h;
}
function peRows() {
  const hist = peHist(), vol = store.get(PE_VOL, {}), g2 = new Set(PV.g2.map(peName));
  return Object.entries(PE.v).map(([name, now]) => ({ name, now, mine: g2.has(name), e: peCalc(name, now, PE.wk, hist, vol), real: (hist[PE.wk] || {})[name] }))
    .sort((a, b) => b.mine - a.mine || !a.e - !b.e || a.name.localeCompare(b.name, "ko"));
}
const peTotal = (rows) => { const s = (u) => rows.filter((r) => r.e && r.e.u === u).reduce((a, r) => a + r.e.n, 0); return [s("p") ? `약 ${round(s("p"))} P/T` : "", s("r") ? `${s("r")}롤` : ""].filter(Boolean).join(" + ") || "-"; };
function peRender() {
  const h = store.get(PE_HIST, null), n = h ? Object.keys(h.weeks).length : 0;
  $("peHistInfo").innerHTML = n ? `이전 파렛트 기록 <b>${n}주</b> 기억하고 있음 (${esc(h.name)})` : `<span class="warn">이전 파렛트 기록이 없습니다. 「파렛트 수량의 건」 엑셀(주별 시트가 있는 양식)을 한 번 넣어 주세요.</span>`;
  if (!PE) { $("peOut").innerHTML = ""; $("btnPeCopy").hidden = true; return; }
  const rows = peRows(), has = rows.some((r) => r.real), no = rows.filter((r) => !r.e);
  const real = (x) => (x ? [x.p ? `${round(x.p)} P/T` : "", x.r ? `${x.r}R` : ""].filter(Boolean).join(" + ") : "");
  const line = (r) => `<tr><td>${esc(r.name)}</td><td class="c">${r.now[0]}</td><td class="c">${fmtNum(r.now[1])}</td><td class="c"><b>${r.e ? esc(peTxt(r.e.n, r.e.u)) : "기록 없음"}</b></td><td class="c">${r.e && r.e.lo !== r.e.hi ? `${round(r.e.lo)} ~ ${round(r.e.hi)}` : ""}</td>${has ? `<td class="c">${esc(real(r.real))}</td>` : ""}<td>${r.e ? esc(r.e.why) + (r.e.few ? " · 기록이 적어 참고만" : "") : ""}</td></tr>`;
  const part = (t, a) => (a.length ? `<tr><td colspan="${has ? 7 : 6}" class="hint" style="padding:6px">${t}: <b>${esc(peTotal(a))}</b></td></tr>` + a.map(line).join("") : "");
  $("peOut").innerHTML = `<div class="box" id="peSum"><b>${esc(PE.etd)}</b> · 모두 오면 전체 <b>${esc(peTotal(rows))}</b>${no.length ? ` · 파렛트 기록이 없어 합계에서 뺀 업체 ${no.length}곳` : ""}<div class="hint">${esc(PE.name)}</div></div>
   <div class="gwrap"><table class="grid" id="peGrid"><tr><th>업체</th><th>품목 수</th><th>수량</th><th>예상</th><th>범위</th>${has ? "<th>적은 값</th>" : ""}<th>근거</th></tr>${part("남효주 업체", rows.filter((r) => r.mine))}${part("계장님 업체", rows.filter((r) => !r.mine))}</table></div>`;
  $("btnPeCopy").hidden = false;
}
function peText() {
  const rows = peRows().filter((r) => r.e), part = (t, a) => (a.length ? `[${t}] ${peTotal(a)}\n` + a.map((r) => `${r.name}  ${peTxt(r.e.n, r.e.u)}`).join("\n") : "");
  return [`${PE.etd} 선박 예상 파렛트 (모든 품목이 올 때, 대략): ${peTotal(rows)}`, part("남효주 업체", rows.filter((r) => r.mine)), part("계장님 업체", rows.filter((r) => !r.mine))].filter(Boolean).join("\n\n");
}
const peBook = async (f) => XLSX.read(await f.arrayBuffer(), { type: "array" });
function peKeep(L, at) { const vol = store.get(PE_VOL, {}), m = store.get(PE_VOL + "_at", {}); vol[L.wk] = L.v; m[L.wk] = at; store.set(PE_VOL, vol); store.set(PE_VOL + "_at", m); }
async function peLearn() {   // 올라가 있는 주별 리스트의 물량을 읽어 기억 (이미 읽은 것은 다시 받지 않음)
  for (const x of (await WeekFile.records()).slice(0, 12)) {
    const wk = String(x.wk).replace(/-/g, ""), at = store.get(PE_VOL + "_at", {})[wk]; if (at && at >= x.at) continue;
    try { const L = peReadList(await peBook(await WeekFile.recordFile(x))); if (L) peKeep(L, x.at); } catch (e) { console.error(e); }
  }
}
async function peUse(file) {
  try {
    const L = peReadList(await peBook(file)); if (!L) { toast("선박 표(ITEM CD · MAKER · ETD 칸)를 찾지 못했습니다. 「선박 및 에어리스트의 건」 엑셀을 넣어 주세요"); return; }
    peKeep(L, new Date().toISOString()); PE = { ...L, name: file.name }; peRender();
  } catch (e) { console.error(e); toast(`리스트를 읽지 못했습니다 (${e.message || e})`); }
}
async function peForm(file) {
  try {
    const got = peReadForm(await peBook(file)), n = Object.keys(got).length; if (!n) { toast("주별 시트(VENDER · MON~FRI)를 찾지 못했습니다"); return; }
    store.set(PE_HIST, { name: file.name, weeks: { ...store.get(PE_HIST, { weeks: {} }).weeks, ...got } }); peRender(); toast(`${n}주의 파렛트 기록을 읽었습니다`);
  } catch (e) { console.error(e); toast(`읽지 못했습니다 (${e.message || e})`); }
}
function peIsKim() {   // 누구인지는 gj/gj.js의 GJ_WHO와 같은 방법
  const q = new URLSearchParams(location.search).get("who"); if (q) return q === "kim";
  let cfg = null; try { cfg = localStorage.getItem("mailmaker_cfg"); } catch (e) {}
  const m = store.get("gj_who_v1", null); return m && m.cfg === cfg ? m.who === "kim" : cfg === "config_kim.xlsx";
}
async function initPalEst() {
  if (peIsKim()) return;   // 계장님 화면은 그대로
  $("peCard").hidden = false;
  bindDrop("dropPe", "peList", "peListName");
  $("peList").addEventListener("change", (e) => { if (e.target.files[0]) peUse(e.target.files[0]); });
  $("peForm").addEventListener("change", (e) => { if (e.target.files[0]) peForm(e.target.files[0]); e.target.value = ""; });
  $("palGrid").addEventListener("change", () => setTimeout(peRender, 0));
  $("btnPeCopy").onclick = async () => { try { await navigator.clipboard.writeText(peText()); toast("예상 표를 복사했습니다"); } catch (e) { toast("복사하지 못했습니다"); } };
  peRender();
  await peLearn(); await WeekFile.pull();
  if (!PE) { let f = null; try { f = await WeekFile.load(); } catch (e) {} if (f && !PE) { await peUse(f); $("peListName").textContent = `${f.name} (넣어 둔 이번 주 리스트)`; } else peRender(); } else peRender();
}
