/* KET 발주서 만들기 · 보내기 전 검사: 계산만 (화면은 ket-order-ui.js, 페이지는 ket-order.html)
   발주서 Sheet1: 순번 | 자재번호 | 업체코드 | 인도처코드 | 수량 | PO | 납품요청일 | (빈칸) | 안내문
     1공장 = ERP 수주 F5, 2공장 = F1 + F2. 품목마다 한 줄(수주수량 합계), 자재번호 오름차순, 순번 1부터.
     PO = 태국1(접수일~납기일), 납품요청일 = 납기일 8자리 숫자.
   업체코드 · 인도처코드 · 안내문 · 포장단위수량은 저장소에 넣지 않는다. 사용자가 넣은 이전 발주서와 ERP 엑셀에서 읽어 이 PC에만 기억한다. */
"use strict";
const KetOrder = (() => {
  const txt = (v) => (v == null ? "" : String(v).replace(/\u00a0/g, " ").trim());
  const key = (v) => txt(v).replace(/\s+/g, " ").toUpperCase();
  const num = (v) => { if (typeof v === "number") return v; const s = txt(v).replace(/,/g, ""); return s && !isNaN(+s) ? +s : NaN; };
  const p2 = (n) => String(n).padStart(2, "0");
  const cmp = (a, b) => { const x = key(a), y = key(b); return x < y ? -1 : x > y ? 1 : 0; };
  const FACT = { F5: 1, F1: 2, F2: 2 };
  const isoOk = (y, m, d) => { const t = new Date(Date.UTC(y, m - 1, d)); return t.getUTCFullYear() === y && t.getUTCMonth() === m - 1 && t.getUTCDate() === d; };
  const days = (a, b) => Math.round((Date.parse(b) - Date.parse(a)) / 864e5);
  const md = (iso) => `${+iso.slice(5, 7)}/${+iso.slice(8)}`;

  // 납품요청일 칸: 20270115 → "2027-01-15", 아니면 ""
  function dueIso(v) {
    const m = txt(v).match(/^(\d{4})(\d{2})(\d{2})$/);
    return m && isoOk(+m[1], +m[2], +m[3]) ? `${m[1]}-${m[2]}-${m[3]}` : "";
  }
  // PO 칸: 태국1(12/16~1/15)
  function parsePo(v) {
    const m = txt(v).match(/^태국\s*(\d)\s*\(\s*(\d{1,2})\/(\d{1,2})\s*~\s*(\d{1,2})\/(\d{1,2})\s*\)$/);
    return m ? { fac: +m[1], from: [+m[2], +m[3]], to: [+m[4], +m[5]], pad: /~\s*0/.test(m[0]) || /\(\s*0/.test(m[0]) } : null;
  }
  const poText = (fac, recv, due, pad) => { const f = (iso) => `${pad ? iso.slice(5, 7) : +iso.slice(5, 7)}/${iso.slice(8)}`; return `태국${fac}(${f(recv)}~${f(due)})`; };
  // 파일 이름: 대아홀딩스 12월 16일 6차 발주서 1공장.xls · … 8차 발주서 (1공장).xls
  function parseName(name) {
    const s = String(name || "").normalize("NFC"), d = s.match(/(\d{1,2})\s*월\s*(\d{1,2})\s*일/), c = s.match(/(\d+)\s*차/), f = s.match(/([12])\s*공장/);
    return { md: d ? [+d[1], +d[2]] : null, cha: c ? +c[1] : 0, fac: f ? +f[1] : 0 };
  }
  const most = (a) => { const m = new Map(); a.forEach((x) => m.set(x, (m.get(x) || 0) + 1)); return a.length ? [...m].sort((x, y) => y[1] - x[1])[0][0] : null; };

  // 발주서 표 → { name, fac, cha, recv, due, lines, codes, notes }. 표가 아니면 null. 첫 번째로 맞는 시트만 읽는다(뒤 시트는 옛 자료)
  function parseSheet(rows, fileName) {
    const h = rows.findIndex((r) => { const s = (r || []).map((x) => txt(x).replace(/\s+/g, "")); return s.includes("자재번호") && s.includes("수량") && s.includes("납품요청일"); });
    if (h < 0) return null;
    const hd = rows[h].map((x) => txt(x).replace(/\s+/g, "")), at = (n) => hd.indexOf(n);
    const c = { no: at("순번"), name: at("자재번호"), vc: at("업체코드"), dc: at("인도처코드"), qty: at("수량"), po: at("PO"), due: at("납품요청일") };
    const lines = [];
    for (let i = h + 1; i < rows.length; i++) {
      const r = rows[i] || [], g = (k) => (c[k] >= 0 ? r[c[k]] : null);
      if (!txt(g("name")) && !txt(g("qty"))) continue;       // 순번 · 코드만 미리 채워 둔 빈 줄
      lines.push({ row: i + 1, no: txt(g("no")), name: txt(g("name")), vc: txt(g("vc")), dc: txt(g("dc")), qty: num(g("qty")), qtyRaw: txt(g("qty")), po: txt(g("po")), due: txt(g("due")) });
    }
    const n = parseName(fileName), pos = lines.map((l) => parsePo(l.po)).filter(Boolean);
    const notes = rows.slice(h).map((r) => { const t = (r || []).slice(c.due + 1).map(txt).find((x) => x.startsWith("※")); return t || ""; }); while (notes.length && !notes[notes.length - 1]) notes.pop();
    return finish({ name: fileName, nameInfo: n, fac: n.fac || most(pos.map((p) => p.fac)) || 0, cha: n.cha, lines, notes, pad: pos.length ? pos[0].pad : false });
  }
  // 접수일 · 납기일 · 코드(가장 많은 값) 채우기
  function finish(s) {
    s.due = most(s.lines.map((l) => dueIso(l.due)).filter(Boolean)) || "";
    const pos = s.lines.map((l) => parsePo(l.po)).filter(Boolean), f = most(pos.map((p) => p.from.join("/")));
    const from = f ? f.split("/").map(Number) : s.nameInfo && s.nameInfo.md; s.recv = "";
    if (from) {
      let y = s.due ? +s.due.slice(0, 4) : new Date().getFullYear();
      if (s.due && p2(from[0]) + p2(from[1]) > s.due.slice(5, 7) + s.due.slice(8)) y--;
      if (isoOk(y, ...from)) s.recv = `${y}-${p2(from[0])}-${p2(from[1])}`;
    }
    s.codes = { vc: most(s.lines.map((l) => l.vc).filter(Boolean)) || "", dc: most(s.lines.map((l) => l.dc).filter(Boolean)) || "" };
    s.id = s.cha && s.recv ? `${s.fac}|${s.recv}|${s.cha}` : `${s.fac}|${s.name}`;
    return s;
  }
  const label = (s) => `${s.cha ? s.cha + "차 " : ""}${s.fac ? s.fac + "공장" : ""}${s.recv ? ` (${md(s.recv)})` : ""}`.trim() || s.name;
  // 이전 발주서인지: 같은 공장이고 접수일 · 차수가 앞선 것. 순서를 알 수 없으면 비교한다
  function isBefore(p, s) {
    if (p.id === s.id || (p.fac && s.fac && p.fac !== s.fac)) return false;
    if (p.recv && s.recv && p.recv !== s.recv) return p.recv < s.recv;
    return p.cha && s.cha ? p.cha < s.cha : true;
  }

  // 체크한 수주 줄 [{fac, name, qty}] → 공장별 품목 합계 {1:[{name,qty,n}], 2:[…]}, 공장을 모르는 줄은 bad
  function group(pick) {
    const out = { 1: new Map(), 2: new Map() }, bad = [];
    for (const x of pick) {
      const f = FACT[x.fac], q = num(x.qty); if (!f || !txt(x.name) || !(q > 0)) { bad.push(x); continue; }
      const k = key(x.name), g = out[f].get(k) || { name: txt(x.name), qty: 0, n: 0 }; g.qty += q; g.n++; out[f].set(k, g);
    }
    const list = (m) => [...m.values()].sort((a, b) => cmp(a.name, b.name));
    return { 1: list(out[1]), 2: list(out[2]), bad };
  }
  const fileName = (o) => `대아홀딩스 ${p2(+o.recv.slice(5, 7))}월 ${o.recv.slice(8)}일 ${o.cha}차 발주서 ${o.fac}공장`;
  // 공장 하나의 발주서. o = {fac, items, cha, recv, due, codes:{vc,dc}, notes, pad}
  function build(o) {
    const items = o.items.filter((x) => x.qty > 0), po = poText(o.fac, o.recv, o.due, o.pad), due = o.due.replace(/-/g, "");
    const lines = items.map((x, i) => ({ row: i + 2, no: String(i + 1), name: x.name, vc: o.codes.vc, dc: o.codes.dc, qty: x.qty, qtyRaw: String(x.qty), po, due }));
    const name = fileName(o);
    return finish({ name, nameInfo: parseName(name), fac: o.fac, cha: o.cha, lines, notes: o.notes || [], pad: !!o.pad });
  }
  // 발주서 → 시트 (지금까지 보낸 발주서와 같은 칸 · 모양)
  function sheet(s) {
    const thin = { style: "thin", color: { rgb: "000000" } }, border = { top: thin, bottom: thin, left: thin, right: thin }, font = { name: "맑은 고딕", sz: 10 };
    const ws = {}, put = (r, c, v, st, z) => { ws[XLSX.utils.encode_cell({ r, c })] = { t: typeof v === "number" ? "n" : "s", v, s: { font, alignment: { vertical: "center" }, ...st, ...(z ? { numFmt: z } : {}) }, ...(z ? { z } : {}) }; };
    const N = (v) => (/^\d+$/.test(v) && !/^0/.test(v) ? +v : v), C = (h) => ({ border, alignment: { horizontal: h, vertical: "center" } });
    ["순번", "자재번호", "업체코드", "인도처코드", "수량", "PO", "납품요청일"].forEach((h, c) => put(0, c, h, { ...C("center"), fill: { patternType: "solid", fgColor: { rgb: "FFFF00" } } }));
    s.lines.forEach((l, i) => {
      put(i + 1, 0, i + 1, C("center")); put(i + 1, 1, l.name, C("left"), "@"); put(i + 1, 2, N(l.vc), C("center")); put(i + 1, 3, N(l.dc), C("center"));
      put(i + 1, 4, l.qty, C("right"), "#,##0"); put(i + 1, 5, l.po, C("center")); put(i + 1, 6, N(l.due), C("center"));
    });
    s.notes.forEach((t, i) => { if (t) put(i, 8, t, { font: { ...font, bold: true } }); });
    ws["!ref"] = `A1:I${Math.max(s.lines.length + 1, s.notes.length)}`;
    ws["!cols"] = [5, 20, 9, 11, 11, 19, 11, 4, 60].map((wch) => ({ wch }));
    return ws;
  }

  // 포장단위수량이 있는 ERP 엑셀 → {품목명: 단위}. 0은 "모름"이라 넣지 않는다. 표가 아니면 null
  function parseUnits(rows) {
    const cl = (x) => txt(x).replace(/[△▽▲▼\s]/g, "");
    const h = rows.slice(0, 20).findIndex((r) => { const s = (r || []).map(cl); return s.includes("포장단위수량") && (s.includes("품목명") || s.includes("자재번호")); });
    if (h < 0) return null;
    const hd = rows[h].map(cl), cN = hd.indexOf("품목명") >= 0 ? hd.indexOf("품목명") : hd.indexOf("자재번호"), cU = hd.indexOf("포장단위수량"), out = {};
    for (const r of rows.slice(h + 1)) { const n = key((r || [])[cN]), u = num((r || [])[cU]); if (n && u > 0) out[n] = u; }
    return out;
  }

  /* 검사. prevs = 이전 발주서들, units = {품목명: 포장단위}, codes = {1:{vc,dc},2:{…}} (기억한 코드)
     결과 { issues:[{lv:"bad"|"warn", type, title, idx:[줄]}], rows:[[{lv,text}]] }. bad = 고쳐야 함, warn = 눈으로 확인 */
  function check(s, prevs, units, codes) {
    const issues = [], rows = s.lines.map(() => []), sum = (ix) => ix.reduce((a, i) => a + (s.lines[i].qty || 0), 0), nf = (n) => n.toLocaleString("en-US");
    const add = (lv, type, title, idx, text) => { if (!idx.length) return; issues.push({ lv, type, title: typeof title === "function" ? title(idx) : title, idx }); idx.forEach((i) => rows[i].push({ lv, text: typeof text === "function" ? text(i) : text })); };
    const file = (lv, type, title) => issues.push({ lv, type, title, idx: [] });
    const pick = (f) => s.lines.map((l, i) => (f(l, i) ? i : -1)).filter((i) => i >= 0);
    if (!s.lines.length) { file("bad", "빈 표", "발주할 줄이 없습니다."); return { issues, rows }; }

    // 1. 중복: 이전 차수와 자재번호 · 수량 · 납품요청일이 모두 같은 줄. 납기가 다르면 다른 주문(4차 · 5차에 실제로 있음)이라 잡지 않는다
    const hit = new Map(), sameDue = new Map();
    for (const p of prevs.filter((x) => isBefore(x, s)).sort((a, b) => (b.recv + p2(b.cha)).localeCompare(a.recv + p2(a.cha)))) {
      const m = new Map(); p.lines.forEach((l) => { const k = key(l.name) + "|" + l.due; (m.get(k) || m.set(k, []).get(k)).push(l.qty); });
      s.lines.forEach((l, i) => { const q = m.get(key(l.name) + "|" + l.due); if (!q || hit.has(i)) return; if (q.includes(l.qty)) { hit.set(i, p); sameDue.delete(i); } else if (!sameDue.has(i)) sameDue.set(i, { p, q }); });
    }
    for (const p of new Set(hit.values())) add("bad", "중복", (ix) => `${label(p)} 발주서와 자재번호·수량·납품요청일이 같은 줄 ${ix.length}개 (합계 ${nf(sum(ix))})`, pick((l, i) => hit.get(i) === p), `${label(p)}와 같음`);
    add("warn", "중복", (ix) => `이전 차수에 같은 납품요청일로 이미 발주한 품목 ${ix.length}개 (수량은 다름)`, pick((l, i) => sameDue.has(i)), (i) => { const x = sameDue.get(i); return `${label(x.p)}에 ${x.q.map(nf).join(", ")}개 있음`; });
    const cnt = new Map(); s.lines.forEach((l) => { if (l.name) cnt.set(key(l.name), (cnt.get(key(l.name)) || 0) + 1); });
    add("bad", "중복", (ix) => `한 발주서 안에 같은 자재번호가 두 번 이상 있는 줄 ${ix.length}개`, pick((l) => cnt.get(key(l.name)) > 1), "이 파일에 또 있음");

    // 2. 수량 · 최소 수량
    add("bad", "수량", (ix) => `자재번호나 수량이 비었거나 수량이 숫자가 아닌 줄 ${ix.length}개`, pick((l) => !l.name || !(l.qty > 0) || !Number.isInteger(l.qty)), "빈칸 또는 잘못된 수량");
    const U = (l) => units[key(l.name)] || 0;
    add("bad", "최소 수량", (ix) => `포장단위로 나누어떨어지지 않는 줄 ${ix.length}개`, pick((l) => l.qty > 0 && U(l) && l.qty % U(l)), (i) => { const l = s.lines[i], u = U(l), d = Math.floor(l.qty / u) * u; return `포장단위 ${nf(u)}의 배수가 아님 (${d ? nf(d) + " 또는 " : ""}${nf(d + u)})`; });
    const noU = pick((l) => l.name && !U(l)); if (noU.length) issues.push({ lv: "warn", type: "최소 수량", title: `포장단위를 몰라서 최소 수량을 확인하지 못한 줄 ${noU.length}개`, idx: noU, unknown: true });

    // 3. 납품요청일 · PO
    add("bad", "납품요청일", (ix) => `납품요청일이 비었거나 20270115 같은 8자리 날짜가 아닌 줄 ${ix.length}개`, pick((l) => !dueIso(l.due)), "납품요청일 형식");
    add("bad", "PO", (ix) => `PO가 「태국1(12/16~1/15)」 형식이 아닌 줄 ${ix.length}개`, pick((l) => !parsePo(l.po)), "PO 형식");
    add("bad", "납품요청일", (ix) => `납품요청일이 PO의 납기일과 다른 줄 ${ix.length}개`, pick((l) => { const p = parsePo(l.po), d = dueIso(l.due); return p && d && p2(p.to[0]) + p2(p.to[1]) !== d.slice(5, 7) + d.slice(8); }), (i) => `PO ${s.lines[i].po}와 다름`);
    if (s.recv) add("warn", "납품요청일", (ix) => `납품요청일이 접수일(${md(s.recv)})에서 1주도 안 되는 줄 ${ix.length}개`, pick((l) => { const d = dueIso(l.due); return d && days(s.recv, d) < 7; }), "접수일에서 1주 안");
    add("warn", "납품요청일", (ix) => `다른 줄과 납품요청일이 다른 줄 ${ix.length}개 (대부분 ${s.due.replace(/-/g, "")})`, pick((l) => { const d = dueIso(l.due); return d && d !== s.due; }), "다른 줄과 날짜 다름");
    if (s.recv) add("warn", "PO", (ix) => `PO의 접수일이 다른 줄과 다른 줄 ${ix.length}개`, pick((l) => { const p = parsePo(l.po); return p && `${p2(p.from[0])}-${p2(p.from[1])}` !== s.recv.slice(5); }), "접수일 다름");
    const n = s.nameInfo || {};
    if (n.md && s.recv && `${p2(n.md[0])}-${p2(n.md[1])}` !== s.recv.slice(5)) file("warn", "PO", `파일 이름 날짜(${n.md.join("/")})와 PO 접수일(${md(s.recv)})이 다릅니다.`);

    // 4. 공장 · 코드
    add("bad", "공장", (ix) => `PO 공장이 ${s.fac}공장이 아닌 줄 ${ix.length}개`, pick((l) => { const p = parsePo(l.po); return p && s.fac && p.fac !== s.fac; }), "다른 공장 PO");
    add("bad", "코드", (ix) => `업체코드나 인도처코드가 빈 줄 ${ix.length}개`, pick((l) => !l.vc || !l.dc), "코드 빈칸");
    const ref = (codes && codes[s.fac]) || {}, vc = ref.vc || s.codes.vc, dc = ref.dc || s.codes.dc;
    add("bad", "코드", (ix) => `업체코드나 인도처코드가 ${s.fac ? s.fac + "공장 " : ""}코드(${vc} · ${dc})와 다른 줄 ${ix.length}개`, pick((l) => l.vc && l.dc && (l.vc !== vc || l.dc !== dc)), "코드 다름");

    // 5. 순번 · 정렬: 다른 발주서에서 붙은 줄이 있으면 여기서도 드러난다
    add("warn", "순번", (ix) => `순번이 이어지지 않는 곳 ${ix.length}곳`, pick((l, i) => +l.no !== (i ? +s.lines[i - 1].no + 1 : 1)), "순번이 안 이어짐");
    add("warn", "정렬", (ix) => `자재번호 오름차순이 깨진 곳 ${ix.length}곳`, pick((l, i) => i && cmp(s.lines[i - 1].name, l.name) > 0), "정렬 순서");
    issues.sort((a, b) => (a.lv === "bad" ? 0 : 1) - (b.lv === "bad" ? 0 : 1));
    return { issues, rows };
  }
  return { key, cmp, dueIso, parsePo, poText, parseName, parseSheet, parseUnits, group, build, sheet, fileName, label, isBefore, check, days, md };
})();
if (typeof module !== "undefined") module.exports = KetOrder;
