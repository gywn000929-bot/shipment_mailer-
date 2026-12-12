/* 차월 선박 요청 현황 기록 (list.html에서 기록, monthly.html에서 보고)
   주간 리스트를 만들 때마다 공장별·ETD별 선박 요청수량과 품목 수를 이 PC(브라우저)에 남긴다.
   같은 날 여러 번 만들면 그날 마지막 것만 남긴다. 최근 40번만 보관. */
"use strict";
const SHIPLOG_LS = "ship_req_log_v1";
const SL_MON = { JAN: 1, FEB: 2, MAR: 3, APR: 4, MAY: 5, JUN: 6, JUL: 7, AUG: 8, SEP: 9, OCT: 10, NOV: 11, DEC: 12 };
const SL_FACS = ["F1", "F2", "F5"];

function slEtdDate(name, ref = new Date()) {   // "ETD 04-DEC-26", "ETD 4 DEC" → Date
  const s = String(name || "").toUpperCase();
  const m = s.match(/(\d{1,2})[\s\-]*([A-Z]{3})(?:[\s\-]*(\d{2,4}))?/);
  if (m && SL_MON[m[2]]) {
    let y = m[3] ? +m[3] : ref.getFullYear(); if (y < 100) y += 2000;
    if (!m[3] && SL_MON[m[2]] < ref.getMonth() + 1 - 6) y += 1;   // 연도 없는 1월 ETD를 12월에 만들면 다음 해
    return new Date(y, SL_MON[m[2]] - 1, +m[1]);
  }
  const n = s.match(/(\d{1,2})\/(\d{1,2})/);
  if (n) { const d = new Date(ref.getFullYear(), +n[1] - 1, +n[2]); if (+n[1] < ref.getMonth() + 1 - 6) d.setFullYear(d.getFullYear() + 1); return d; }
  return null;
}
const slYm = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;

function recordShipLog(out) {
  if (!out || !out.etd || !out.etd.length || !out.ship) return;
  const now = new Date(), day = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}-${String(now.getDate()).padStart(2, "0")}`;
  const etd = out.etd.map((n) => { const d = slEtdDate(n, now); return { name: n, ym: d ? slYm(d) : "", day: d ? `${d.getMonth() + 1}/${d.getDate()}` : n }; });
  const fac = {}, month = {};   // fac: ETD별 수량·품목 수, month: 달별 수량·서로 다른 품목 수
  for (const f of SL_FACS) fac[f] = { qty: etd.map(() => 0), items: etd.map(() => 0) };
  const sets = {};
  for (const r of out.ship) {
    const x = fac[r.fac]; if (!x) continue;
    r.q.forEach((v, k) => {
      if (!v) return; x.qty[k] += v; x.items[k] += 1;
      const ym = etd[k] && etd[k].ym; if (!ym) return;
      const m = (month[ym] = month[ym] || {}), mf = (m[r.fac] = m[r.fac] || { qty: 0, items: 0 });
      mf.qty += v; const sk = `${ym}|${r.fac}`; (sets[sk] = sets[sk] || new Set()).add(r.cd); mf.items = sets[sk].size;
    });
  }
  const log = store.get(SHIPLOG_LS, []).filter((e) => e.day !== day);
  log.push({ day, at: now.toISOString(), etd, fac, month });
  log.sort((a, b) => a.day.localeCompare(b.day));
  store.set(SHIPLOG_LS, log.slice(-40));
}
