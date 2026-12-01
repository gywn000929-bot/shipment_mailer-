/* 주간 파렛트 수량 취합 (pallet.html)
   "2026년 파렛트 갯수 기입 양식.xlsx"와 같은 모양: 시트 이름 = 그 주 월요일(yyyymmdd), 업체 × 월~금, TOTAL.
   칸에는 "3"(파렛트), "3B"(박스), "8R"(롤), "0.5" 처럼 적는다. 합계는 단위별로 따로 더한다(엑셀 SUM은 글자를 0으로 셈). */
"use strict";
const PAL_LS = "pallet_week_v1";
const PAL_VLS = "pallet_vendors_v1";
const DAYS = ["MON", "TUE", "WED", "THU", "FRI"], DAYS_KO = ["월", "화", "수", "목", "금"];
const PAL_G1 = ["ASIREL", "BIT", "JST", "KET", "SL", "TSE", "경신", "기성전선", "뉴콘", "대성테크", "더콘", "명보케이블", "보성", "부천공업", "삼풍", "삼화전자공업", "상아 TRADING", "세일테크", "에코로아", "엔에이치티", "엠이", "엠이시시스텍", "이테크", "정우 RTI", "태진", "하이테크", "한림", "행성사"];
const PAL_G2 = ["대아산업", "대일-CST", "반도기전 김해", "반도기전 진영", "번영하이테크", "성우실업", "연호", "위성단자", "태양기전", "태양단자", "필룩스"];
const PV = store.get(PAL_VLS, { g1: PAL_G1, g2: PAL_G2 });
const PW = store.get(PAL_LS, {});   // { "20261123": { "연호": ["5","","","0.5",""] } }
const ymd = (d) => `${d.getFullYear()}${pad2(d.getMonth() + 1)}${pad2(d.getDate())}`;
const mondayOf = (d) => { const x = new Date(d); x.setHours(0, 0, 0, 0); x.setDate(x.getDate() - ((x.getDay() + 6) % 7)); return x; };
const UNIT = { "": "P/T", B: "B", R: "R" };
function parseCell(v) {   // "3" → {n:3,u:""}, "3B" → {n:3,u:"B"}, "8 R" → {n:8,u:"R"}, "3P/T" → {n:3,u:""}
  const s = clean(v).toUpperCase().replace(/\s+/g, "").replace(/P\/?T$|PLT$|PL$/, "");
  if (!s) return null;
  const m = s.match(/^(\d+(?:\.\d+)?)([BR]?)$/);
  return m ? { n: Number(m[1]), u: m[2] } : { bad: true };
}
function addUp(cells) {   // 단위별 합
  const t = { "": 0, B: 0, R: 0 }; let bad = 0;
  for (const c of cells) { const p = parseCell(c); if (!p) continue; if (p.bad) { bad++; continue; } t[p.u] += p.n; }
  return { t, bad };
}
const round = (n) => Math.round(n * 100) / 100;
const totalText = ({ t }) => Object.entries(t).filter(([, n]) => n).map(([u, n]) => `${round(n)}${u ? u : " P/T"}`).join(" + ") || "0";
const week = () => $("palWeek").value.replace(/-/g, "");
const rowsOf = (wk) => PW[wk] || (PW[wk] = {});
const allVendors = () => [...PV.g1, ...PV.g2];

function renderPal() {
  const wk = week(), R = rowsOf(wk);
  const line = (v) => {
    const cells = R[v] || [], s = addUp(cells);
    return `<tr><td class="stick">${esc(v)}</td>${DAYS.map((_, k) => `<td><input class="q" style="width:64px;text-align:center" data-v="${esc(v)}" data-k="${k}" value="${esc(cells[k] || "")}" placeholder=" "></td>`).join("")}<td class="c">${s.bad ? '<span class="warn">? </span>' : ""}<b>${esc(totalText(s))}</b></td></tr>`;
  };
  const dayTot = (list) => `<tr><td class="stick"><b>합계</b></td>${DAYS.map((_, k) => `<td class="c"><b>${esc(totalText(addUp(list.map((v) => (R[v] || [])[k]))))}</b></td>`).join("")}<td class="c"><b>${esc(totalText(addUp(list.flatMap((v) => R[v] || []))))}</b></td></tr>`;
  const head = `<tr><th class="stick">업체</th>${DAYS.map((d, k) => `<th>${d} (${DAYS_KO[k]})</th>`).join("")}<th>TOTAL</th></tr>`;
  $("palGrid").innerHTML = head + `<tr><td colspan="7" class="hint" style="padding:6px">위 묶음 (계장님 업체)</td></tr>` + PV.g1.map(line).join("") + dayTot(PV.g1)
    + `<tr><td colspan="7" class="hint" style="padding:6px">아래 묶음 (남효주 업체)</td></tr>` + PV.g2.map(line).join("") + dayTot(PV.g2);
  const all = addUp(allVendors().flatMap((v) => R[v] || []));
  $("palSum").innerHTML = `<b>${wk.slice(0, 4)}-${wk.slice(4, 6)}-${wk.slice(6)}</b> 주 · 전체 <b>${esc(totalText(all))}</b>`
    + (all.bad ? ` · <span class="warn">읽지 못한 칸 ${all.bad}개 (숫자, 숫자+B, 숫자+R 로 적어 주세요)</span>` : "");
  $("palMail").value = palMail();
}
function palMail() {
  const wk = week(), R = rowsOf(wk), mon = new Date(+wk.slice(0, 4), +wk.slice(4, 6) - 1, +wk.slice(6));
  const wn = Math.floor((mon.getDate() - 1) / 7) + 1;
  const who = $("palWho").value === "g1" ? PV.g1 : $("palWho").value === "g2" ? PV.g2 : allVendors();
  const fmtV = (v) => DAYS.map((_, k) => { const p = parseCell((R[v] || [])[k]); return p && !p.bad && p.n ? `${DAYS_KO[k]}:${round(p.n)}${p.u || "P/T"}` : ""; }).filter(Boolean).join(" ");
  const lines = who.map((v) => `${v}  ${fmtV(v)}`.trimEnd());
  return `제목: ${mon.getMonth() + 1}월 ${wn}주 선박 파렛트 수량의 건\n\n계장님 수고 많으십니다.\n하기 금주 선박 파렛트 수량입니다.\n취합 시 참조 부탁드립니다.\n\n${lines.join("\n")}\n\n감사합니다.`;
}

// ---------------------------------------------------------------- 엑셀 (양식과 같은 모양)
function palSheet(wk) {
  const R = rowsOf(wk), thin = { style: "thin", color: { rgb: "000000" } }, border = { top: thin, bottom: thin, left: thin, right: thin };
  const c = (v, o = {}) => ({ v, t: typeof v === "number" ? "n" : "s", s: { border: o.nb ? undefined : border, font: { name: "맑은 고딕", sz: 10, bold: !!o.b }, alignment: { horizontal: o.al || "center", vertical: "center" }, ...(o.bg ? { fill: { patternType: "solid", fgColor: { rgb: o.bg } } } : {}) } });
  const val = (s) => { const p = parseCell(s); return p && !p.bad && !p.u ? p.n : clean(s); };   // 파렛트 숫자는 숫자로, 3B·8R은 글자 그대로(양식과 같게)
  const row = (v) => [c(v, { al: "left" }), ...DAYS.map((_, k) => c(val((R[v] || [])[k]))), c(totalText(addUp(R[v] || [])), { b: true })];
  const tot = (list, label) => [c(label, { b: true, bg: "F2F2F2" }), ...DAYS.map((_, k) => c(totalText(addUp(list.map((v) => (R[v] || [])[k]))), { b: true, bg: "F2F2F2" })), c(totalText(addUp(list.flatMap((v) => R[v] || []))), { b: true, bg: "F2F2F2" })];
  const aoa = [[c("", { nb: true }), c("", { nb: true }), c("", { nb: true }), c("", { nb: true }), c("", { nb: true }), c("DATE", { b: true }), c(Number(wk), { b: true })],
    [c("VENDER", { b: true, bg: "D9E1F2" }), ...DAYS.map((d) => c(d, { b: true, bg: "D9E1F2" })), c("TOTAL", { b: true, bg: "D9E1F2" })],
    ...PV.g1.map(row), tot(PV.g1, "TTL"), ...PV.g2.map(row), tot(PV.g2, "TTL"), tot(allVendors(), "전체")];
  const ws = XLSX.utils.aoa_to_sheet(aoa); ws["!cols"] = [{ wch: 16 }, ...DAYS.map(() => ({ wch: 10 })), { wch: 16 }];
  return ws;
}
function palDownloadNew() {
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, palSheet(week()), week());
  download(new Blob([XLSX.write(wb, { type: "array", bookType: "xlsx" })]), `파렛트 수량_${week()}.xlsx`);
}
async function palAppendTo(file) {   // 양식 파일 맨 앞에 이번 주 시트를 넣은 새 파일 (원본은 그대로)
  try {
    const wb = XLSX.read(await file.arrayBuffer(), { type: "array", cellStyles: true, cellDates: true });
    const wk = week();
    if (wb.SheetNames.includes(wk)) { if (!confirm(`${wk} 시트가 이미 있습니다. 이 화면의 내용으로 바꿀까요?`)) return; delete wb.Sheets[wk]; wb.SheetNames = wb.SheetNames.filter((s) => s !== wk); }
    wb.Sheets[wk] = palSheet(wk); wb.SheetNames.unshift(wk);
    download(new Blob([XLSX.write(wb, { type: "array", bookType: "xlsx", cellStyles: true })]), file.name.replace(/\.xlsx?$/i, "") + `_${wk}추가.xlsx`);
    toast(`${wk} 시트를 맨 앞에 넣은 새 파일을 받았습니다`);
  } catch (e) { console.error(e); toast(`양식 파일을 읽지 못했습니다 (${e.message || e})`); }
}
async function palImport(file) {   // 양식 파일에서 이 주(시트 이름) 내용을 불러오기
  try {
    const wb = XLSX.read(await file.arrayBuffer(), { type: "array" }), wk = week();
    const sn = wb.SheetNames.includes(wk) ? wk : null;
    if (!sn) { toast(`${wk} 시트가 없습니다. 위에서 주를 바꿔 보세요 (있는 시트: ${wb.SheetNames.slice(0, 4).join(", ")} …)`); return; }
    const rows = sheetRows(wb, sn), h = rows.findIndex((r) => r && hkP(r[0]) === "VENDER"); if (h < 0) { toast("VENDER 머리글을 찾지 못했습니다"); return; }
    const R = rowsOf(wk); let n = 0;
    for (const r of rows.slice(h + 1)) {
      const v = clean((r || [])[0]); if (!v || /^(TTL|전체|합계)$/i.test(v)) continue;
      const vv = allVendors().find((x) => hkP(x) === hkP(v)) || v;
      if (!allVendors().includes(vv)) PV.g2.push(vv);
      R[vv] = DAYS.map((_, k) => clean(r[k + 1])); n++;
    }
    store.set(PAL_LS, PW); store.set(PAL_VLS, PV); renderPal(); toast(`${sn} 시트에서 ${n}개 업체를 불러왔습니다`);
  } catch (e) { console.error(e); toast(`읽지 못했습니다 (${e.message || e})`); }
}
const hkP = (v) => clean(v).replace(/[\s\-]/g, "").toUpperCase();

function initPal() {
  const q = new URLSearchParams(location.search).get("week");
  $("palWeek").value = fmtDate(mondayOf(q ? parseISO(q) : new Date()));
  $("palWeek").addEventListener("change", () => { $("palWeek").value = fmtDate(mondayOf(parseISO($("palWeek").value))); renderPal(); });
  $("palWho").value = new URLSearchParams(location.search).get("who") === "kim" ? "all" : "g2";
  $("palWho").addEventListener("change", () => { $("palMail").value = palMail(); });
  $("palGrid").addEventListener("change", (e) => {
    const t = e.target; if (t.dataset.v == null) return;
    const R = rowsOf(week()), a = R[t.dataset.v] || (R[t.dataset.v] = ["", "", "", "", ""]);
    a[+t.dataset.k] = clean(t.value); store.set(PAL_LS, PW);
    const y = $("palWrap").scrollTop; renderPal(); $("palWrap").scrollTop = y;
  });
  $("btnPalVendors").onclick = () => {
    const g2 = prompt("아래 묶음(남효주 업체) — 쉼표로 구분", PV.g2.join(", ")); if (g2 == null) return;
    const g1 = prompt("위 묶음(계장님 업체) — 쉼표로 구분", PV.g1.join(", ")); if (g1 == null) return;
    PV.g1 = splitList(g1); PV.g2 = splitList(g2); store.set(PAL_VLS, PV); renderPal();
  };
  $("btnPalReset").onclick = () => { if (!confirm("업체 목록을 양식의 원래 목록으로 되돌릴까요?")) return; PV.g1 = PAL_G1.slice(); PV.g2 = PAL_G2.slice(); store.set(PAL_VLS, PV); renderPal(); };
  $("btnPalClear").onclick = () => { if (!confirm(`${week()} 주에 적은 내용을 지울까요?`)) return; PW[week()] = {}; store.set(PAL_LS, PW); renderPal(); };
  $("btnPalDl").onclick = palDownloadNew;
  $("btnPalCopy").onclick = async () => { try { await navigator.clipboard.writeText($("palMail").value); toast("메일 본문을 복사했습니다"); } catch { $("palMail").select(); toast("Ctrl+C로 복사하세요"); } };
  $("palForm").addEventListener("change", (e) => { const f = e.target.files[0]; if (f) palAppendTo(f); e.target.value = ""; });
  $("palImp").addEventListener("change", (e) => { const f = e.target.files[0]; if (f) palImport(f); e.target.value = ""; });
  renderPal();
}
