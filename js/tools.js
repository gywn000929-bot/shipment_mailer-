/* 작은 도구 (tools.html)
   1. USD 출고단가 계산: 한국단가 ÷ 환율 × (1 + 마진). 소수점 5자리(6자리에서 반올림). 버림 값도 같이 보여 준다
      (정산은 반올림·버림 중 본사가 약간 손해 보는 쪽 = 낮은 값을 고른다는 부장님 기준).
   2. 대아산업 픽업 요청 메일: 주문서 번호 + 품명·수량·픽업일 → 제목·본문 (수기 발주 금지, 주문서로만)
   1-1. 반올림 칸 클릭 복사, 달별 적용 환율 기억, 부장님께 "○○ 단가 전산 입력의 건" 보고 메일(표 포함)
   3. 미결 트래커: 아직 안 끝난 건을 적어 두는 표. 이 PC에 저장, 엑셀로 받기/불러오기(계장님과 파일로 주고받기) */
"use strict";
const TL_LS = { rate: "tools_rate_v1", track: "tools_track_v1", pick: "tools_pick_v1", months: "tools_rate_month_v1", title: "tools_title_v1" };
const TL_MONTH_SEED = { "2026-09": "1370", "2026-10": "1350", "2026-11": "1330" };   // 지난 적용 환율
const tlCopied = new Set();   // 반올림 칸을 눌러 복사한 줄 (이 화면을 연 동안만)
const WHO = new URLSearchParams(location.search).get("who") === "kim" ? "kim" : "nam";
const ME = WHO === "kim" ? { intro: "대아홀딩스 김민지 계장입니다.", cc: "ejkim@kdaea.com, hjnam@kdaea.com" } : { intro: "대아홀딩스 남효주입니다.", cc: "ejkim@kdaea.com, minji3907@kdaea.com" };

// ---------------------------------------------------------------- 1. 단가
function usdRows() {
  const rate = toNum($("tlRate").value), mg = toNum($("tlMargin").value) / 100, dp = Math.max(0, Math.min(8, toNum($("tlDp").value)));
  const f = 10 ** dp;
  return $("tlPrices").value.split(/\r?\n/).map((l) => l.trim()).filter(Boolean).map((l) => {
    let parts = l.split(/\t|\s{2,}/).map((x) => x.trim()).filter(Boolean);
    if (parts.length === 1) { const m = l.match(/^(.*?)\s+([\d,.]+)\s*원?$/); if (m) parts = [m[1], m[2]]; }   // "품목 14.8" 처럼 한 칸만 띄운 경우
    const krw = toNum(parts[parts.length - 1]), nm = parts.length > 1 ? parts.slice(0, -1).join(" ") : "";
    const raw = rate ? (krw / rate) * (1 + mg) : 0;
    const rnd = Math.round(raw * f) / f, cut = Math.floor(raw * f) / f;
    return { nm, krw, raw, rnd, cut, pick: Math.min(rnd, cut) };
  });
}
function renderUsd() {
  const dp = toNum($("tlDp").value), rows = usdRows(), fx = (n) => n.toFixed(dp);
  store.set(TL_LS.rate, { rate: $("tlRate").value, margin: $("tlMargin").value, dp: $("tlDp").value });
  $("tlUsd").innerHTML = rows.length ? `<table><tr><th>품목</th><th>한국단가(원)</th><th>계산값</th><th>반올림 (눌러서 복사)</th><th>버림</th><th>정산에 쓸 값(낮은 쪽)</th></tr>`
    + rows.map((r, i) => `<tr><td>${esc(r.nm)}</td><td>${r.krw.toLocaleString()}</td><td class="hint">${r.raw.toFixed(dp + 3)}</td><td data-cp="${fx(r.rnd)}" data-row="${i}" style="cursor:pointer;${tlCopied.has(i + "|" + fx(r.rnd)) ? "background:#EAF1F8;text-decoration:line-through;" : ""}" title="눌러서 복사"><b>${fx(r.rnd)}</b></td><td>${fx(r.cut)}</td><td>${fx(r.pick)}${r.pick !== r.rnd ? ' <span class="tag">버림</span>' : ""}</td></tr>`).join("") + `</table>` : `<div class="hint">한 줄에 하나씩 "품목명 [탭] 한국단가" 또는 단가만 적으세요. 엑셀에서 두 칸을 복사해 붙여넣어도 됩니다.</div>`;
  renderMonths(); renderTlMail();
}
function renderMonths() {   // 달별 적용 환율: 누르면 환율 칸에 들어간다
  const m = { ...TL_MONTH_SEED, ...store.get(TL_LS.months, {}) };
  const keys = Object.keys(m).sort().slice(-6);
  $("tlMonths").innerHTML = `<label>달별 환율</label>` + keys.map((k) => `<button type="button" class="sm${clean($("tlRate").value) === m[k] ? " on" : ""}" data-rate="${esc(m[k])}">${+k.slice(5)}월 ${toNum(m[k]).toLocaleString()}</button>`).join("")
    + `<button type="button" class="sm" id="btnRateKeep">지금 환율을 이번 달로 기억</button>`;
}
function tlMailParts() {
  const dp = toNum($("tlDp").value), rows = usdRows().filter((r) => r.krw), title = clean($("tlTitle").value) || "〔건명〕";
  const rate = toNum($("tlRate").value), mg = $("tlMargin").value;
  const subject = `${title} 단가 전산 입력의 건`;
  const td = (c, th, right) => `<${th ? "th" : "td"} style="border:1px solid #808080;padding:3px 8px;${th ? "background:#2E5C8A;color:#fff;" : ""}${right ? "text-align:right;" : ""}">${esc(c)}</${th ? "th" : "td"}>`;
  const table = `<table style="border-collapse:collapse;font-family:'맑은 고딕',Calibri,sans-serif;font-size:10pt"><tr>${td("품목", 1)}${td("한국단가(원)", 1)}${td("USD 단가", 1)}</tr>`
    + rows.map((r) => `<tr>${td(r.nm)}${td(r.krw.toLocaleString(), 0, 1)}${td(r.rnd.toFixed(dp), 0, 1)}</tr>`).join("") + "</table>";
  const head = `부장님 수고 많으십니다.\n하기 ${title} USD 단가 전산 입력 완료했습니다.\n적용 환율 ${rate.toLocaleString()}원 · 마진 ${mg}% (한국단가 ÷ 환율 × (1 + 마진))`;
  const plain = `${head}\n\n${rows.map((r) => `${r.nm}\t${r.krw.toLocaleString()}\t${r.rnd.toFixed(dp)}`).join("\n")}\n\n감사합니다.`;
  const html = `<div style="font-family:'맑은 고딕',Calibri,sans-serif;font-size:10pt">${esc(head).replace(/\n/g, "<br>")}<br><br>${table}<br>감사합니다.</div>`;
  return { subject, html, plain, n: rows.length };
}
function renderTlMail() {
  const m = tlMailParts(); store.set(TL_LS.title, $("tlTitle").value);
  $("tlMail").innerHTML = m.n ? `<b>제목: ${esc(m.subject)}</b><br><br>${m.html}` : `<span class="hint">위에 단가를 넣으면 보고 메일이 만들어집니다.</span>`;
}

// ---------------------------------------------------------------- 2. 대아산업 픽업
function pickMail() {
  const mon = nextMonday(), [m, w] = weekLabel(mon), wk = clean($("pkWeek").value) || `${m}월 ${w}주`;
  const po = clean($("pkPo").value) || "〔번호〕";
  const items = $("pkItems").value.split(/\r?\n/).map((l) => l.trim()).filter(Boolean).map((l) => l.split(/\t|\s{2,}|\s*\/\s*/).map((x) => x.trim()).filter(Boolean));
  const due = items.map((x) => x[2]).find(Boolean) || "〔납기〕";
  const list = items.length ? items.map((x, i) => `${i + 1}. 품명 : ${x[0] || ""}\n   수량 : ${x[1] ? toNum(x[1]).toLocaleString() : ""}\n   픽업일정 : ${x[2] || ""}`).join("\n\n") : "1. 품명 : PP-MOD C10B\n   수량 : 〔35,000〕\n   픽업일정 : 〔2026.11.25(수)〕";
  const subject = `출하요청의 건(${wk})>> 대아 주문서 ${po}`;
  const body = `안녕하세요. ${ME.intro}\n수고 많으십니다.\n\n이번 주 선박 요청 수량에 따라 ${wk}분에 대해 주문서 송부하오니\n첨부 파일 확인하시어 해당 납기일(${due})에 출하될 수 있도록 협조 부탁드립니다.\n\n${list}\n\n유사 시 해당 일자에 출하 불가하다면 입고 일정과 사유 회신 더불어 부탁드립니다.\n\n감사합니다.`;
  return { subject, body, to: "sale@daeatube.com, songdh40@daeatube.com", cc: ME.cc };
}
function renderPick() {
  const m = pickMail();
  store.set(TL_LS.pick, { week: $("pkWeek").value, po: $("pkPo").value, items: $("pkItems").value });
  $("pkOut").value = `받는 사람: ${m.to}\n참조: ${m.cc}\n제목: ${m.subject}\n\n${m.body}`;
  $("pkMailto").href = `mailto:${encodeURIComponent(m.to).replace(/%2C%20/g, ",")}?cc=${encodeURIComponent(m.cc)}&subject=${encodeURIComponent(m.subject)}&body=${encodeURIComponent(m.body)}`;
}

// ---------------------------------------------------------------- 3. 미결 트래커
const TR_COLS = [["st", "상태", 80], ["vendor", "업체", 110], ["item", "품번 / 건명", 170], ["what", "내용", 300], ["due", "예정·기한", 100], ["next", "다음 할 일", 260]];
const TR_ST = ["긴급", "대기", "확인", "협의 중", "반영", "회신", "끝"];
const TR_SEED = [   // 인수인계 리포트(11/14 기준) 미결 9건
  ["긴급", "Molex (진영)", "51216-1000 · M020-011924 · F1", "요청 1,000 · 태국 Short Del. 11/18 URGENT. 진영 재고 0, 타사 수배 불가", "12월 중순", "업데이트 오는 대로 태국(Ning)에 공유, 주 1회 반도에 재확인"],
  ["대기", "Molex (진영)", "34062-0023", "요청 10,200 중 5,400만 11월 마지막 주 예상, 주문서 47930 건은 1월 마지막 주", "11월 말 / 1월 말", "11월 말 입고 수량 확인"],
  ["대기", "Molex (진영)", "35189-0281", "24,000 · 요청 납기 11/23 대비 지연", "12월 4주", "입고 시 선박 배정"],
  ["대기", "AMP (김해)", "179463-1 · M020-000590 · F1", "에어 잔량 3,000", "11/24", "입고 확인 → 다음 에어에 실기"],
  ["확인", "대일CST", "DDFA 11-3.0 (TI) 난연", "11/3 출고 후 미납 31,000 · 출고 일정 회신 대기", "미정", "임수경 대리에게 일정 재요청"],
  ["확인", "대일CST", "SDIN-2", "11/9 미납 9,000 → 11/12 명세서 수신", "11/12", "명세서 수량이 9,000인지 확인 후 종결"],
  ["협의 중", "대일CST", "DFA-375M / DT5-2.8 / DT5-3.2 CLR", "단종예정, 대아 단독 재고 125K / 212K / 111K", "-", "부장님 협의 결과 확인"],
  ["반영", "태양단자", "단가 변경", "기존 재고 14.4원 소진 후 다음 발주부터 14.8원", "다음 발주", "주문서 작성 전 단가 확인, 전산 단가 수정 여부 확인"],
  ["회신", "위성단자", "포캐스트", "10/19 업체가 포캐스트 요청", "-", "제공 여부·주기 확인"],
].map((r) => Object.fromEntries(TR_COLS.map(([k], i) => [k, r[i]])));
let TR = store.get(TL_LS.track, null) || { rows: TR_SEED, at: "" };
const saveTr = () => { TR.at = new Date().toISOString(); store.set(TL_LS.track, TR); };
function renderTrack() {
  const q = clean($("trQ").value).toLowerCase(), hideDone = $("trHide").checked;
  const rows = TR.rows.map((r, i) => ({ r, i })).filter(({ r }) => (!hideDone || r.st !== "끝") && (!q || Object.values(r).join(" ").toLowerCase().includes(q)));
  $("trGrid").innerHTML = `<tr>${TR_COLS.map(([, h]) => `<th>${h}</th>`).join("")}<th></th></tr>`
    + rows.map(({ r, i }) => `<tr class="${r.st === "긴급" ? "neg" : r.st === "끝" ? "gone" : ""}">` + TR_COLS.map(([k, , w]) => k === "st"
      ? `<td><select data-i="${i}" data-k="st">${TR_ST.map((s) => `<option ${s === r.st ? "selected" : ""}>${s}</option>`).join("")}</select></td>`
      : `<td><input class="q" style="width:${w}px;text-align:left" data-i="${i}" data-k="${k}" value="${esc(r[k] || "")}" placeholder=" "></td>`).join("")
      + `<td><a href="#" data-del="${i}" style="color:#9ca3af;text-decoration:none">×</a></td></tr>`).join("");
  $("trInfo").textContent = `${TR.rows.filter((r) => r.st !== "끝").length}건 진행 중 · ${TR.rows.filter((r) => r.st === "끝").length}건 끝` + (TR.at ? ` · 저장 ${koStamp(TR.at)}` : "");
}
function trWorkbook() {
  const ws = XLSX.utils.aoa_to_sheet([TR_COLS.map(([, h]) => h), ...TR.rows.map((r) => TR_COLS.map(([k]) => r[k] || ""))]);
  ws["!cols"] = TR_COLS.map(([, , w]) => ({ wch: Math.round(w / 7) }));
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "미결 트래커"); return wb;
}
async function trImport(f) {
  try {
    const wb = XLSX.read(await f.arrayBuffer(), { type: "array" }), rows = sheetRows(wb, wb.SheetNames[0]);
    const h = (rows[0] || []).map(clean), idx = TR_COLS.map(([, n]) => h.indexOf(n));
    if (idx.filter((x) => x >= 0).length < 3) throw new Error("머리글(상태·업체·품번 / 건명…)이 맞지 않습니다");
    TR.rows = rows.slice(1).filter((r) => r && r.some((c) => clean(c))).map((r) => Object.fromEntries(TR_COLS.map(([k], j) => [k, idx[j] >= 0 ? clean(r[idx[j]]) : ""])));
    saveTr(); renderTrack(); toast(`${TR.rows.length}건을 불러왔습니다`);
  } catch (e) { toast(`${f.name}: ${e.message || e}`); }
}

// ---------------------------------------------------------------- 묶기
function initTools() {
  const r = store.get(TL_LS.rate, {}); if (r.rate) $("tlRate").value = r.rate; if (r.margin) $("tlMargin").value = r.margin; if (r.dp) $("tlDp").value = r.dp;
  ["tlRate", "tlMargin", "tlDp", "tlPrices"].forEach((id) => $(id).addEventListener("input", renderUsd));
  $("btnUsdCopy").onclick = async () => { const t = usdRows().map((x) => `${x.nm}\t${x.rnd.toFixed(toNum($("tlDp").value))}`).join("\n"); try { await navigator.clipboard.writeText(t); toast("반올림 값을 복사했습니다(엑셀에 붙여넣기)"); } catch { toast("복사하지 못했습니다"); } };
  const p = store.get(TL_LS.pick, {}); if (p.week) $("pkWeek").value = p.week; if (p.po) $("pkPo").value = p.po; if (p.items) $("pkItems").value = p.items;
  ["pkWeek", "pkPo", "pkItems"].forEach((id) => $(id).addEventListener("input", renderPick));
  $("btnPkCopy").onclick = async () => { const m = pickMail(); try { await navigator.clipboard.writeText(m.body); toast("본문을 복사했습니다"); } catch { toast("복사하지 못했습니다"); } };
  $("trGrid").addEventListener("change", (e) => { const t = e.target; if (t.dataset.i == null) return; TR.rows[+t.dataset.i][t.dataset.k] = clean(t.value); saveTr(); if (t.dataset.k === "st") renderTrack(); else $("trInfo").textContent = `저장 ${koStamp(new Date().toISOString())}`; });
  $("trGrid").addEventListener("click", (e) => { const a = e.target.closest("a[data-del]"); if (!a) return; e.preventDefault(); if (confirm("이 줄을 지울까요? (끝난 건은 상태를 '끝'으로 바꾸면 남겨 둘 수 있습니다)")) { TR.rows.splice(+a.dataset.del, 1); saveTr(); renderTrack(); } });
  $("trQ").addEventListener("input", renderTrack); $("trHide").addEventListener("change", renderTrack);
  $("btnTrAdd").onclick = () => { TR.rows.unshift({ st: "대기", vendor: "", item: "", what: "", due: "", next: "" }); saveTr(); renderTrack(); };
  $("btnTrDl").onclick = () => download(new Blob([XLSX.write(trWorkbook(), { type: "array", bookType: "xlsx" })]), `미결 트래커_${fmtDate(new Date()).replace(/-/g, "")}.xlsx`);
  $("trImp").addEventListener("change", (e) => { const f = e.target.files[0]; if (f) trImport(f); e.target.value = ""; });
  $("tlTitle").value = store.get(TL_LS.title, "") || ""; $("tlTitle").addEventListener("input", renderTlMail);
  $("tlUsd").addEventListener("click", async (e) => { const c = e.target.closest("td[data-cp]"); if (!c) return; try { await navigator.clipboard.writeText(c.dataset.cp); tlCopied.add(c.dataset.row + "|" + c.dataset.cp); renderUsd(); toast(`${c.dataset.cp} 복사`); } catch { toast("복사하지 못했습니다"); } });
  $("tlMonths").addEventListener("click", (e) => {
    const b = e.target.closest("button"); if (!b) return;
    if (b.id === "btnRateKeep") { const d = new Date(), k = `${d.getFullYear()}-${pad2(d.getMonth() + 1)}`; store.set(TL_LS.months, { ...store.get(TL_LS.months, {}), [k]: clean($("tlRate").value) }); toast(`${d.getMonth() + 1}월 환율로 기억했습니다`); renderMonths(); return; }
    $("tlRate").value = b.dataset.rate; renderUsd();
  });
  $("btnTlMail").onclick = async () => { const m = tlMailParts(); if (!m.n) return toast("단가를 먼저 넣으세요"); try { await navigator.clipboard.write([new ClipboardItem({ "text/html": new Blob([m.html], { type: "text/html" }), "text/plain": new Blob([m.plain], { type: "text/plain" }) })]); toast("보고 메일 본문을 복사했습니다"); } catch { toast("복사가 막혀 있습니다. 미리보기를 직접 골라 복사하세요"); } };
  $("btnTlSubj").onclick = async () => { try { await navigator.clipboard.writeText(tlMailParts().subject); toast("제목을 복사했습니다"); } catch { toast("복사하지 못했습니다"); } };
  renderUsd(); renderPick(); renderTrack();
}
