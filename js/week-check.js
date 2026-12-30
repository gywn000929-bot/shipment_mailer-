/* 수량 자동 대조 (week.html): 고른 주에 모인 파일로 두 가지를 저절로 맞춰 본다.
   ① KET 출하내역 ↔ 전산 입고   계산은 ket-check.html과 같은 cmpCalc(ket-rpa.js)
   ② 인보이스 ↔ 전산 입고       그 주 인보이스를 모두 더해 견준다(입고 파일은 하나로 여러 인보이스를 받치므로)
   파일이나 칸을 확실히 알아보지 못하면 "이상 없음"이라고 하지 않고 "직접 확인 필요"로 둔다.
   ket-rpa.js · invoice.js · week-hub.js 뒤에 불러온다. */
"use strict";
const wcN = (v) => ivN(v).replace(/[’'`]/g, "").replace(/\([^)]*\)/g, "").replace(/(PCS|EA)$/, "");
const WC_QTY = ["INVOICEQTY", "INVQTY", "QTY", "QUANTITY", "수량"];
const WC_KEY = new Set([...IV_GUESS.key, ...IV_GUESS.desc].map(wcN));
const WC_IN_KEY = [...new Set([...COLS.key, ...COLS.name].map(hn))];
const WC_TOTAL = /^(SUB|GRAND)?\s*TOTAL|^(합계|총계|소계|계)$/i;

/** 여러 파일에 겹쳐 든 줄은 한 번만 센다(누적으로 받은 입고 파일 등). 날짜 · 납품번호가 없는 줄은 같은 줄인지 알 수 없어 그대로 둔다 */
function wcMerge(tables) {
  const have = new Map(), out = []; let dup = 0;
  for (const t of tables) {
    const mine = new Map();
    for (const x of tableRows(t)) {
      if (x.date || x.dlv) {
        const k = JSON.stringify([x.code, x.qty, x.date, x.dlv, x.po, x.vendor, x.name]), n = (mine.get(k) || 0) + 1; mine.set(k, n);
        if (n <= (have.get(k) || 0)) { dup++; continue; }
      }
      out.push(x);
    }
    for (const [k, n] of mine) have.set(k, Math.max(n, have.get(k) || 0));
  }
  return { rows: out, dup };
}
async function wcBooks(recs) {   // 못 읽은 파일 이름은 bad에
  const tables = [], bad = [];
  for (const r of recs) { try { const t = await readBook(wkFile(r)); if (t.length) tables.push(...t); else bad.push(r.name); } catch (e) { console.error(e); bad.push(r.name); } }
  return { tables, bad };
}

// ---------------------------------------------------------------- ① KET 출하 ↔ 입고
function wcKet(ship, inb) {
  const notes = [], check = [];
  if (ship.bad.length) check.push(`품번 · 수량 칸을 찾지 못한 출하내역: ${ship.bad.join(", ")}`);
  if (inb.bad.length) check.push(`품번 · 수량 칸을 찾지 못한 입고 파일: ${inb.bad.join(", ")}`);
  if (!ship.tables.length || !inb.tables.length) return { check, notes, rows: [] };
  const s = wcMerge(ship.tables), i = wcMerge(inb.tables), ket = i.rows.filter((x) => isKetVendor(x.vendor));
  if (!ket.length) { check.push("입고 파일에서 한국단자(KET) 줄을 찾지 못했습니다"); return { check, notes, rows: [] }; }
  if (s.dup + i.dup) notes.push(`여러 파일에 겹친 ${s.dup + i.dup}줄은 한 번만 셌습니다`);
  const last = ket.map((x) => x.date).filter((d) => /^\d{4}-/.test(d)).sort().pop() || "";
  const late = last ? s.rows.filter((x) => /^\d{4}-/.test(x.date) && x.date > last) : [];
  if (late.length) notes.push(`마지막 입고일(${md(last)}) 뒤에 출하된 ${late.length}줄은 아직 입고 전으로 보고 뺐습니다`);
  const { rows } = cmpCalc(s.rows.filter((x) => !late.includes(x)), ket, false);
  if (!rows.some((r) => r.sn)) check.push("견줄 출하 줄이 없습니다. 더 최근 입고 파일을 넣어 주세요");
  else if (!rows.some((r) => r.sn && r.inN)) check.push("출하내역과 입고 파일에 같은 품번이 하나도 없습니다. 같은 기간 파일인지 봐 주세요");
  if (rows.some((r) => r.st === "입고만 있음")) notes.push("입고만 있음 = 이 주 출하내역에 없는 품번. 지난주에 출하된 물건일 수 있습니다");
  return { check, notes, rows: rows.map((r) => ({ code: r.code, name: r.name, a: r.sn ? r.s : null, b: r.inN ? r.i : null, d: r.d, st: r.st })) };
}

// ---------------------------------------------------------------- ② 인보이스 ↔ 입고
function wcInvTable(wb) {   // 품번 · 수량 머리글이 뚜렷한 표 하나. 없거나 어느 장인지 모르면 null
  const found = [];
  for (const sn of wb.SheetNames) {
    const rows = sheetRows(wb, sn);
    for (let i = 0; i < Math.min(40, rows.length); i++) {
      const h = (rows[i] || []).map(wcN), q = WC_QTY.map((n) => h.flatMap((c, k) => (c === n ? [k] : []))).find((a) => a.length);
      const keys = h.flatMap((c, k) => (WC_KEY.has(c) ? [k] : []));
      if (q && keys.length) { found.push({ sn, qty: q, keys, body: rows.slice(i + 1) }); break; }
    }
  }
  const inv = found.filter((t) => /INV/i.test(t.sn)), t = found.length === 1 ? found[0] : inv.length === 1 ? inv[0] : null;   // 패킹리스트까지 두 번 세지 않게
  if (!t || t.qty.length !== 1) return null;
  const q = t.qty[0], isNum = (v) => v != null && clean(v) !== "" && !isNaN(+String(v).replace(/,/g, ""));
  const body = t.body.filter((r) => r && isNum(r[q]) && !r.some((c) => WC_TOTAL.test(clean(c))));
  return body.length ? { ...t, qty: q, body } : null;
}
function wcInv(invs, inb) {   // invs: [{name, no:[번호], t}]
  const notes = [], check = [];
  const bad = invs.filter((v) => !v.t).map((v) => v.name);
  if (bad.length) check.push(`품번 · 수량 표를 확실히 찾지 못한 인보이스: ${bad.join(", ")}`);
  if (inb.bad.length) check.push(`품번 · 수량 칸을 찾지 못한 입고 파일: ${inb.bad.join(", ")}`);
  const byNo = {}; for (const v of invs) for (const no of new Set(v.no.map(whBase))) (byNo[no] = byNo[no] || []).push(v.name);
  const twice = Object.entries(byNo).filter(([, f]) => f.length > 1);
  if (twice.length) { check.push(`번호가 같은 인보이스가 두 개 이상입니다(${twice.map(([no, f]) => `${no}: ${f.join(", ")}`).join(" / ")}). 아래 인보이스 칸에서 예전 것을 빼 주세요`); return { check, notes, rows: [] }; }
  const ok = invs.filter((v) => v.t); if (!ok.length || !inb.tables.length) return { check, notes, rows: [] };
  // 어느 칸끼리 품번이 맞는지는 실제로 가장 많이 맞는 칸으로 고른다(파일마다 ITEM CD · 품명이 다르게 들어 있음)
  let best = null;
  for (const col of WC_IN_KEY) {
    const ts = inb.tables.map((t) => ({ ...t, cols: { ...t.cols, key: t.head.findIndex((h) => hn(h) === col), name: t.head.findIndex((h, k) => hn(h) !== col && k !== t.cols.qty && COLS.name.map(hn).includes(hn(h))) } }));
    if (ts.some((t) => t.cols.key < 0)) continue;
    const m = wcMerge(ts), set = new Set(m.rows.map((x) => ivKey(x.code)));
    const pick = ok.map((v) => v.t.keys.map((k) => { const ks = [...new Set(v.t.body.map((r) => ivKey(r[k])).filter(Boolean))]; return { k, n: ks.length, hit: ks.filter((x) => set.has(x)).length }; }).sort((a, b) => b.hit - a.hit)[0]);
    const score = pick.reduce((a, p) => a + p.hit, 0);
    if (!best || score > best.score) best = { score, m, pick };
  }
  if (!best) { check.push("입고 파일마다 품번 칸이 달라 견주지 못했습니다"); return { check, notes, rows: [] }; }
  const low = ok.filter((v, i) => best.pick[i].hit * 2 < best.pick[i].n || !best.pick[i].hit);
  if (low.length) check.push(`입고 파일과 품번이 절반도 안 맞는 인보이스(견주지 않음): ${low.map((v) => v.name).join(", ")}`);
  const map = new Map(), rcv = new Map();
  ok.forEach((v, i) => { if (low.includes(v)) return; for (const r of v.t.body) { const c = clean(r[best.pick[i].k]), k = ivKey(c); if (!k) continue; const g = map.get(k) || { code: c, name: new Set(), a: 0 }; g.a += toNum(r[v.t.qty]); g.name.add(v.name); map.set(k, g); } });
  for (const x of best.m.rows) rcv.set(ivKey(x.code), (rcv.get(ivKey(x.code)) || 0) + x.qty);
  if (!map.size) return { check, notes, rows: [] };
  if (best.m.dup) notes.push(`여러 입고 파일에 겹친 ${best.m.dup}줄은 한 번만 셌습니다`);
  const extra = [...rcv.keys()].filter((k) => !map.has(k)).length;
  if (extra) notes.push(`인보이스에 없는 입고 ${extra}품목은 세지 않았습니다`);
  const ord = { "입고 없음": 0, "입고 적음": 1, "입고 많음": 2, "일치": 3 };
  const rows = [...map].map(([k, g]) => { const b = rcv.has(k) ? rcv.get(k) : null, d = (b || 0) - g.a; return { code: g.code, name: [...g.name].join(", "), a: g.a, b, d, st: b == null ? "입고 없음" : d < 0 ? "입고 적음" : d > 0 ? "입고 많음" : "일치" }; })
    .sort((x, y) => ord[x.st] - ord[y.st] || cmp0(x.code, y.code));
  if (rows.some((r) => r.st === "입고 없음")) notes.push("지난주에 입고됐거나 재고에서 나간 품목도 입고 없음으로 나옵니다");
  return { check, notes, rows };
}
const cmp0 = (a, b) => (a < b ? -1 : a > b ? 1 : 0);

// ---------------------------------------------------------------- 화면
function wcCard(title, cols, res, link) {
  const bad = res.rows.filter((r) => r.st !== "일치"), cnt = {}; for (const r of bad) cnt[r.st] = (cnt[r.st] || 0) + 1;
  const diff = Object.entries(cnt).map(([k, n]) => `${k} ${n}건`).join(" · "), okN = res.rows.length - bad.length;
  const head = res.wait || [res.check.length ? "직접 확인 필요" : "", diff || (!res.check.length ? `모두 일치 (${okN}품목)` : "")].filter(Boolean).join(" · ");
  const cls = res.wait ? "" : res.check.length ? "warn" : bad.length ? "bad" : "good";
  return `<div class="wc ${cls}"><h3>${esc(title)}</h3><p class="wcHead"><b>${esc(head)}</b>${diff && okN ? ` <small>일치 ${okN}품목</small>` : ""}</p>`
    + [...res.check, ...res.notes].map((t) => `<p class="hint">${esc(t)}</p>`).join("")
    + (bad.length ? `<details><summary>안 맞는 품목 ${bad.length}개 보기</summary><div style="overflow:auto"><table class="grid"><thead><tr>${cols.map((c) => `<th>${esc(c)}</th>`).join("")}</tr></thead><tbody>`
      + bad.map((r) => `<tr class="${/없음|누락|적음/.test(r.st) ? "bad" : "warn"}"><td>${esc(r.code)}</td><td>${esc(r.name)}</td><td>${fmtN(r.a)}</td><td>${fmtN(r.b)}</td><td>${r.d > 0 ? "+" : ""}${fmtN(r.d)}</td><td>${esc(r.st)}</td></tr>`).join("") + `</tbody></table></div></details>` : "")
    + `<a class="btn sm" href="${esc(whQ(link[0]))}">${esc(link[1])} →</a></div>`;
}
const wcNone = (o) => { const miss = Object.entries(o).filter(([, a]) => !a.length).map(([k]) => k); return miss.length ? { wait: `${miss.join(" · ")} 파일을 기다리는 중`, check: [], notes: [], rows: [] } : null; };
let wcSig = "", wcRun = 0;
async function wcRender() {   // whRender가 부른다. 파일이 그대로면 다시 계산하지 않는다
  const box = $("wcOut"); if (!box || wkIsKim()) return;
  const by = (role) => WH_RECS.filter((r) => r.role === role), ship = by("ketShip"), inv = by("invoice"), inb = by("inbound");
  const sig = JSON.stringify([wkCur(), ...[...ship, ...inv, ...inb].map((r) => [r.id, r.at])]); if (sig === wcSig) return;
  wcSig = sig; const run = ++wcRun;
  $("wcSec").hidden = false; box.textContent = "대조하는 중…";
  const fail = (e) => { console.error(e); return { check: ["대조하다 오류가 났습니다. 아래 화면에서 직접 봐 주세요"], notes: [], rows: [] }; };
  const inbT = await wcBooks(inb);
  let ket = wcNone({ "KET 출하내역": ship, "전산 입고": inb }), iv = wcNone({ "인보이스": inv, "전산 입고": inb });
  if (!ket) try { ket = wcKet(await wcBooks(ship), inbT); } catch (e) { ket = fail(e); }
  if (!iv) try {
    const list = [];
    for (const r of inv) { let t = null; try { t = wcInvTable(XLSX.read(r.data, { type: "array", cellDates: true })); } catch (e) { console.error(e); } list.push({ name: r.name, no: whNos(r.name).length ? whNos(r.name) : whNos(await whInvText(r)), t }); }
    iv = wcInv(list, inbT);
  } catch (e) { iv = fail(e); }
  if (run !== wcRun) return;   // 그 사이 주나 파일이 바뀜
  box.innerHTML = wcCard("KET 출하 ↔ 입고", ["품번", "입고 품목명", "출하", "입고", "차이", "상태"], ket, ["ket-check.html", "KET 대조 화면"])
    + wcCard("인보이스 ↔ 입고", ["품번", "인보이스 파일", "인보이스", "입고", "차이", "상태"], iv, ["invoice.html", "인보이스 대조 화면"]);
}
