/* 메일 첨부 → 주차 데이터 (week.html)
   아침 메일 정리(inbox_router.py)가 이 PC에 저장한 첨부를, 메일을 받은 날의 주차 · 종류 칸에 저절로 넣는다.
   - 이 PC의 메일 작성기 프로그램(127.0.0.1)에서만 받는다. 인터넷으로 나가지 않고, 메일은 읽기만 한다.
   - 한 번 넣은 첨부는 기억해 두고 다시 넣지 않는다(사용자가 뺀 파일이 되살아나지 않게).
   - 같은 이름의 다른 파일이 이미 있으면 덮어쓰지 않고 이름 뒤에 (업체 MMDD)를 붙여 따로 넣는다.
   week.js · inbox-pick.js · week-hub.js 뒤에 불러온다. */
"use strict";
const WM_SEEN_LS = "week_mail_seen_v1";   // { 첨부 id: 메일 받은 날 }
const WM_KEEP_DAYS = 60;
const WM_XLS = /\.(xlsx|xlsm|xls)$/i;
const WM_TYPES = {   // 메일 종류(inbox_rules.json key) → 주차 칸
  ket_ship: { role: "ketShip", ext: WM_XLS },
  invoice: { role: "invoice", ext: WM_XLS },
  customs: { role: "permit", ext: /\.pdf$/i, not: /수입/ },   // 이 칸은 수출필증만. 수입필증 · 수입신고는 넣지 않는다
  th_request: { role: "request", ext: WM_XLS },
  vendor_reply: { role: "reply", ext: WM_XLS },
};
/** 정리 결과(today.json) → 넣을 첨부 목록. 오래된 메일 먼저 */
function wmPlan(today, seen) {
  const out = [], ids = new Set();
  for (const m of [...(today.mails || []), ...(today.recent || [])]) {
    const t = WM_TYPES[m.type], d = String(m.received || "").match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (!t || !d) continue;
    for (const f of m.files || []) {
      if (ids.has(f.id) || seen[f.id] || !t.ext.test(f.name) || (t.not && t.not.test(`${m.subject || ""} ${f.name}`))) continue;
      ids.add(f.id);
      out.push({ id: f.id, name: f.name, role: t.role, day: d[0], at: m.received, week: wkKey(new Date(+d[1], d[2] - 1, +d[3])), tag: `${m.vendor || "메일"} ${d[2]}${d[3]}` });
    }
  }
  return out.sort((a, b) => (a.at < b.at ? -1 : a.at > b.at ? 1 : 0));
}
const wmSame = (a, b) => { const x = new Uint8Array(a), y = new Uint8Array(b); return x.length === y.length && x.every((v, i) => v === y[i]); };
/** 넣었으면 true, 똑같은 파일이 이미 있으면 false */
async function wmPut(it, bytes) {
  const have = (await wkList(it.week)).filter((r) => r.role === it.role);
  if (have.some((r) => wmSame(r.data, bytes))) return false;
  const used = new Set(have.map((r) => r.name)), dot = it.name.lastIndexOf("."), base = it.name.slice(0, dot), ext = it.name.slice(dot);
  let name = it.name;
  for (let k = 1; used.has(name); k++) name = `${base} (${it.tag}${k > 1 ? "-" + k : ""})${ext}`;
  await wkPut(it.week, it.role, { name, bytes }, "메일");
  return true;
}
let wmBusy = false;
async function wmRun() {
  if (wmBusy) return; wmBusy = true;
  const msg = (t) => { $("wmMsg").textContent = t; };
  $("wmBtn").disabled = true; msg("메일에서 받은 파일을 확인하는 중…");
  try {
    if (!(await ibFindBridge())) { msg("이 PC의 메일 작성기 프로그램이 꺼져 있어 메일 첨부를 가져오지 못했습니다. 켠 뒤 「다시 확인」을 누르거나, 아래 칸에 직접 넣어 주세요."); return; }
    const today = (await ibApi("/api/inbox/today")).today;
    if (!today) { msg("아직 메일 정리를 한 적이 없습니다. 「오늘 메일 정리」 화면에서 먼저 정리해 주세요."); return; }
    const old = fmtDate(new Date(Date.now() - WM_KEEP_DAYS * 864e5));
    const seen = Object.fromEntries(Object.entries(store.get(WM_SEEN_LS, {})).filter(([, d]) => d >= old));
    const by = {}; let n = 0, fail = 0;
    for (const it of wmPlan(today, seen)) {
      try {
        if (await wmPut(it, await (await ibFile(it.id)).arrayBuffer())) { n++; by[it.week] = (by[it.week] || 0) + 1; }
        seen[it.id] = it.day; store.set(WM_SEEN_LS, seen);
      } catch (e) { fail++; console.error("메일 첨부 넣기 실패", it.name, e); }
    }
    msg((n ? `메일에서 ${n}개 넣음 (${Object.keys(by).sort().map((w) => `${wkLabel(w)} ${by[w]}개`).join(", ")})` : "새로 넣을 메일 첨부가 없습니다")
      + (fail ? ` · ${fail}개는 가져오지 못했습니다` : "") + ` · 마지막 메일 정리 ${today.generated}`);
    if (n) await whRender();
  } catch (e) { msg("메일 첨부를 가져오지 못했습니다: " + (e.message || e)); }
  finally { wmBusy = false; $("wmBtn").disabled = false; }
}
window.addEventListener("DOMContentLoaded", () => {
  if (wkIsKim()) return;   // 계장님 화면은 그대로
  $("wmBar").hidden = false; $("wmBtn").onclick = wmRun; wmRun();
});
