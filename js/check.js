/* 수주 등록 확인: 태국 주문서 원본(Order No|Seq|Item cd|…|Qty|…|Item nm|Item spec) ↔ 전산 수주현황 엑셀 비교.
   🗓 지난주 PO 점검: Outlook에서 지난주 월~일에 받은 주문서 첨부를 모두 모아 주문번호별 목록 + 수주현황에 올렸는지(올림/안 올림/일부만).
   모든 처리는 브라우저 안에서만 한다. */
"use strict";

// 주문번호 앞 2자리(공장) → 수주현황 거래처코드. 여기 없는 공장은 수주현황에서 가장 많이 쓰인 거래처를 기준으로 삼는다.
const CK_FACTORY = { F1: "1010", F2: "1060" };
const CK_OPT_KEY = "ck_opts_v1";

const ckState = { orders: [], status: null, result: null, mail: null }; // mail: {state, msg, days, orders:[주문서처럼 읽은 메일 첨부], at}
const CK_MAIL_KEY = "ck_mail_days_v1";

const ckS = (v) => (v === null || v === undefined ? "" : String(v)).trim();
const ckNorm = (v) => ckS(v).normalize("NFKC").replace(/\s+/g, " ").toUpperCase();
const ckKeyNorm = (v) => ckNorm(v).replace(/[\s.\-_/()△▽▲▼↑↓]/g, ""); // △▽: 전산 화면의 정렬 표시
const ckEsc = (s) => ckS(s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));

function ckNum(v) {
  if (typeof v === "number") return v;
  const s = ckS(v).replace(/,/g, "");
  if (!s || isNaN(Number(s))) return null;
  return Number(s);
}
/** 엑셀 날짜(일련번호·Date·문자열) → "YYYY-MM-DD" */
function ckDate(v) {
  if (v === null || v === undefined || v === "") return "";
  if (typeof v === "number") {
    const d = new Date(Math.round((Math.floor(v) - 25569) * 86400000));
    return d.toISOString().slice(0, 10);
  }
  if (v instanceof Date) return new Date(v.getTime() - v.getTimezoneOffset() * 60000).toISOString().slice(0, 10);
  const m = ckS(v).match(/(\d{4})[-./](\d{1,2})[-./](\d{1,2})/);
  return m ? `${m[1]}-${m[2].padStart(2, "0")}-${m[3].padStart(2, "0")}` : ckS(v);
}
/** 글자 비교: 공백·대소문자·전각 차이는 무시. 수주현황의 '?'(전산에서 깨진 글자)는 아무 글자 하나로 본다. */
function ckSameText(orderVal, statusVal) {
  const a = ckNorm(orderVal), b = ckNorm(statusVal);
  if (a === b) return true;
  if (!b.includes("?")) return false;
  const re = new RegExp("^" + b.replace(/[.*+^${}()|[\]\\]/g, "\\$&").replace(/\?/g, ".?") + "$");
  return re.test(a);
}
/* 품명: 태국 주문서와 전산 품목 마스터는 같은 품목도 표기가 조금 다르다
   (예: "SRGW 0.3SQ WHT (BOSUNG)" ↔ "SRGW 0.3SQ(12/0.18) WHT"). 괄호 안(메이커·심선 구성)과 색 약어 차이는 같은 품목으로 본다. */
const CK_COLOR = { WHITE: "WHT", BLACK: "BLK", YELLOW: "YEL", BLUE: "BLU", GREEN: "GRN", ORANGE: "ORG", GRAY: "GRY", GREY: "GRY", BROWN: "BRN", PINK: "PNK", VIOLET: "VIO", PURPLE: "PUR", CLEAR: "CLR", NATURAL: "NAT" };
function ckNameCore(v) {
  return ckNorm(v).replace(/\([^()]*\)/g, " ").replace(/\([^()]*\)/g, " ").split(/[^A-Z0-9.#가-힣?]+/).filter(Boolean)
    .map((t) => CK_COLOR[t] || t).sort().join(" ");
}
/** 0 = 글자까지 같음, 1 = 표기만 다름(같은 품목으로 봄), 2 = 다름 */
function ckNameLevel(orderVal, statusVal) {
  if (ckSameText(orderVal, statusVal)) return 0;
  const a = ckNameCore(orderVal), b = ckNameCore(statusVal);
  return a && a === b ? 1 : 2;
}
/** 품명이 얼마나 비슷한지 0~1. 태국 주문서와 전산 품목 마스터는 같은 품목도 이름이 꽤 다르다
    (예: "MG630591T WHT (KET)" ↔ "MG630591T", "PVC TUBE PINK (DAEMYUNG)" ↔ "TIE PINK TUBE (NEW)"). */
const CK_COLORS = new Set([...Object.values(CK_COLOR), "RED"]);
function ckNameTokens(v) { return ckNorm(v).split(/[^A-Z0-9가-힣]+/).filter(Boolean).map((t) => CK_COLOR[t] || t); }
function ckNameSim(orderVal, statusVal) {
  if (ckSameText(orderVal, statusVal)) return 1;
  const A = ckNameTokens(orderVal), B = ckNameTokens(statusVal);
  if (!A.length || !B.length) return 0;
  // 양쪽 다 색이 적혀 있는데 겹치는 색이 하나도 없으면 다른 품목이다 (RED ↔ BLUE)
  const ca = A.filter((t) => CK_COLORS.has(t)), cb = new Set(B.filter((t) => CK_COLORS.has(t)));
  if (ca.length && cb.size && !ca.some((t) => cb.has(t))) return 0;
  const sb = new Set(B); let hit = 0;
  for (const t of new Set(A)) if (sb.has(t)) hit++;
  const tok = hit / Math.min(new Set(A).size, sb.size);
  const a = A.join(""), b = B.join(""); let i = 0;
  while (i < a.length && i < b.length && a[i] === b[i]) i++;
  const pre = i >= 4 ? i / Math.min(a.length, b.length) : 0;
  return Math.max(tok, pre);
}
const CK_NAME_BAD = 0.34;   // 이보다 덜 비슷하면 "품명 다름"
const CK_NAME_LOOK = 0.6;   // 이보다 덜 비슷하면 "눈으로 확인" 목록에 표시

/** 한 주문 안에서 주문서 줄(O)과 수주현황 줄(S)을 순서를 지키며 짝짓는다.
    전산은 수주순번을 1부터 빈틈없이 다시 매기므로 순번 숫자로는 짝을 지을 수 없다(주문서 Seq에는 빠진 번호가 있음).
    수량이 같고 품명이 비슷한 줄끼리 맞추고, 남는 줄은 빠짐/남는 줄로 둔다. */
function ckAlign(O, S) {
  const n = O.length, m = S.length, GAP = -1;
  const pair = (o, s) => (ckSameNum(o.qty, s.qty) ? 3 : -2) + 2 * ckNameSim(o.name, s.name) + (ckSameText(o.unit, s.unit) ? 0 : -1);
  const D = Array.from({ length: n + 1 }, () => new Float64Array(m + 1));
  for (let i = 1; i <= n; i++) D[i][0] = i * GAP;
  for (let j = 1; j <= m; j++) D[0][j] = j * GAP;
  for (let i = 1; i <= n; i++) for (let j = 1; j <= m; j++)
    D[i][j] = Math.max(D[i - 1][j - 1] + pair(O[i - 1], S[j - 1]), D[i - 1][j] + GAP, D[i][j - 1] + GAP);
  const out = []; let i = n, j = m;
  while (i > 0 || j > 0) {
    const pv = i > 0 && j > 0 ? pair(O[i - 1], S[j - 1]) : -Infinity;
    if (pv > 2 * GAP && D[i][j] === D[i - 1][j - 1] + pv) out.push([O[--i], S[--j]]); // 점수가 같으면 짝짓지 않고 빠짐/남는 줄로 둔다
    else if (i > 0 && D[i][j] === D[i - 1][j] + GAP) out.push([O[--i], null]);
    else if (j > 0 && D[i][j] === D[i][j - 1] + GAP) out.push([null, S[--j]]);
    else out.push([O[--i], S[--j]]);
  }
  return out.reverse();
}
const ckSameNum = (a, b) => a !== null && b !== null && Math.abs(a - b) < 1e-6;

/** 시트에서 머리글 줄을 찾아 {열이름(정규화): 열번호}와 데이터 줄을 돌려준다. */
function ckFindTable(wb, needs) {
  for (const name of wb.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, raw: true, defval: null });
    for (let i = 0; i < Math.min(rows.length, 30); i++) {
      const head = (rows[i] || []).map(ckKeyNorm);
      if (needs.every((n) => [].concat(n).some((a) => head.includes(ckKeyNorm(a))))) {
        const col = {};
        head.forEach((h, c) => { if (h && !(h in col)) col[h] = c; });
        return { col, rows: rows.slice(i + 1), headRow: i };
      }
    }
  }
  return null;
}
/** 열 이름은 여러 후보를 줄 수 있다(전산 화면마다 머리글이 조금 다름). 처음 찾은 열의 값을 돌려준다. */
const ckGet = (t, row, ...names) => { for (const n of names) { const c = t.col[ckKeyNorm(n)]; if (c !== undefined) return row[c]; } return null; };

function ckParseOrder(t, fileName) {
  const lines = [];
  for (const r of t.rows) {
    const no = ckS(ckGet(t, r, "Order No")), seq = ckNum(ckGet(t, r, "Seq"));
    if (!no || seq === null) continue;
    lines.push({
      file: fileName, no: no.toUpperCase(), seq,
      itemCd: ckS(ckGet(t, r, "Item cd")), type: ckS(ckGet(t, r, "DO/EEI/EX")),
      date: ckDate(ckGet(t, r, "Delivery date")), unit: ckS(ckGet(t, r, "Unit")),
      qty: ckNum(ckGet(t, r, "Qty")), price: ckNum(ckGet(t, r, "Price")),
      name: ckS(ckGet(t, r, "Item nm")), spec: ckS(ckGet(t, r, "Item spec")), maker: ckS(ckGet(t, r, "Maker Nm")),
    });
  }
  return lines;
}
function ckParseStatus(t, fileName) {
  const lines = [];
  t.rows.forEach((r, i) => {
    const no = ckS(ckGet(t, r, "수주번호"));
    if (!no) return; // 거래처 계 / 합계 줄
    lines.push({
      file: fileName, row: t.headRow + 2 + i, no: no.toUpperCase(), seq: ckNum(ckGet(t, r, "수주순번", "순번")),
      custNo: ckS(ckGet(t, r, "고객주문번호")).toUpperCase(),
      vendCd: ckS(ckGet(t, r, "거래처코드")), vend: ckS(ckGet(t, r, "거래처명")),
      itemCd: ckS(ckGet(t, r, "품목코드")), name: ckS(ckGet(t, r, "품목명")), spec: ckS(ckGet(t, r, "규격")),
      unit: ckS(ckGet(t, r, "단위", "수주단위")), qty: ckNum(ckGet(t, r, "수주수량")), price: ckNum(ckGet(t, r, "수주단가")), hasPrice: t.col[ckKeyNorm("수주단가")] !== undefined,
      date: ckDate(ckGet(t, r, "납기일자")), prodSite: ckS(ckGet(t, r, "생산사업장")),
    });
  });
  return lines;
}

/** 전산이 내보낸 .xls 중에는 EXTERNSHEET 기록이 규격과 달라 읽기가 멈추는 것이 있다.
    값과는 상관없는 기록이라, 그 기록만 건너뛰게 바꿔서 다시 읽는다. */
function ckFixXls(buf) {
  const cfb = XLSX.CFB.read(new Uint8Array(buf), { type: "array" });
  const ent = XLSX.CFB.find(cfb, "Workbook") || XLSX.CFB.find(cfb, "Book");
  const d = ent.content;
  for (let i = 0; i + 4 <= d.length;) {
    const id = d[i] | (d[i + 1] << 8), len = d[i + 2] | (d[i + 3] << 8);
    if (id === 0x17) { d[i] = 0xff; d[i + 1] = 0x0f; } // 0x0017 EXTERNSHEET → 쓰이지 않는 번호
    i += 4 + len;
  }
  return XLSX.CFB.write(cfb, { type: "array" });
}

/** 파일 하나를 읽어 주문서인지 수주현황인지 알아낸다. */
async function ckReadFile(file, bufIn) {
  const buf = bufIn || await file.arrayBuffer();
  let wb;
  try { wb = XLSX.read(buf, { type: "array" }); } catch (e) {
    try { wb = XLSX.read(ckFixXls(buf), { type: "array" }); } catch (e2) { return { kind: "bad", name: file.name, msg: "엑셀로 열 수 없음 (엑셀에서 열어 .xlsx로 다시 저장해 넣어 보세요)" }; }
  }
  const st = ckFindTable(wb, ["수주번호", ["수주순번", "순번"], "수주수량"]);
  if (st) return { kind: "status", name: file.name, lines: ckParseStatus(st, file.name) };
  const od = ckFindTable(wb, ["Order No", "Seq", "Qty"]);
  if (od) return { kind: "order", name: file.name, lines: ckParseOrder(od, file.name) };
  return { kind: "bad", name: file.name, msg: "주문서도 수주현황도 아님 (머리글을 못 찾음)" };
}

/** 비교. 결과: {issues:[…], okCount, orders:[…요약], noFile:[…], notUploaded:[…]} */
function ckCompare(orderFiles, status, opt) {
  const issues = [];
  const add = (level, kind, no, seq, msg, o, s) => issues.push({ level, kind, no, seq, msg, o: o || null, s: s || null });

  // 주문서: 같은 주문번호가 여러 파일에 있으면 처음 것만 쓴다
  const orders = new Map(); // no -> {file, lines: Map(seq->line)}
  const dupFiles = [];
  for (const f of orderFiles) {
    for (const l of f.lines) {
      let o = orders.get(l.no);
      if (!o) { o = { file: f.name, lines: new Map() }; orders.set(l.no, o); }
      if (o.file !== f.name) { if (!dupFiles.includes(`${l.no} (${o.file} / ${f.name})`)) dupFiles.push(`${l.no} (${o.file} / ${f.name})`); continue; }
      if (o.lines.has(l.seq)) add("err", "주문서 이상", l.no, l.seq, "주문서 원본 안에 같은 순번이 두 번 있습니다", l, null);
      else o.lines.set(l.seq, l);
    }
  }

  // 수주현황 색인 + 자체 점검
  const sIdx = new Map(); // no -> Map(seq -> [lines])
  for (const s of status.lines) {
    if (!sIdx.has(s.no)) sIdx.set(s.no, new Map());
    const m = sIdx.get(s.no);
    if (!m.has(s.seq)) m.set(s.seq, []);
    m.get(s.seq).push(s);
  }
  // 공장별 기준 거래처: 정해진 값이 없으면 수주현황에서 가장 많이 쓰인 거래처
  const facCount = {};
  for (const s of status.lines) { const f = s.no.slice(0, 2); (facCount[f] = facCount[f] || {})[s.vendCd] = (facCount[f][s.vendCd] || 0) + 1; }
  const facVend = {}, vendName = {};
  for (const s of status.lines) vendName[s.vendCd] = s.vend;
  for (const f of Object.keys(facCount)) facVend[f] = CK_FACTORY[f] || Object.entries(facCount[f]).sort((a, b) => b[1] - a[1])[0][0];

  for (const s of status.lines) {
    const f = s.no.slice(0, 2);
    if (s.vendCd !== facVend[f])
      add("err", "공장 다름", s.no, s.seq, `${f} 주문인데 거래처가 ${s.vendCd} ${s.vend} 로 올라가 있습니다 (${f}는 ${facVend[f]} ${vendName[facVend[f]] || ""})`, null, s);
    if (s.custNo && s.custNo !== s.no)
      add("err", "주문번호 다름", s.no, s.seq, `고객주문번호(${s.custNo})와 수주번호(${s.no})가 다릅니다`, null, s);
  }
  for (const [no, m] of sIdx) for (const [seq, arr] of m)
    if (arr.length > 1) add("err", "중복 등록", no, seq, `수주현황에 같은 수주번호·순번이 ${arr.length}번 있습니다 (엑셀 ${arr.map((x) => x.row).join(", ")}행)`, null, arr[0]);

  // 줄 단위 비교
  let okCount = 0;
  const loose = []; // 품명이 꽤 달라 보이지만 같은 줄로 본 것(눈으로 확인용)
  const pairs = []; // 수량까지 같은 짝 (품목코드 기억용)
  const summary = [], notUploaded = [];
  const itemMap = opt.itemMap || {};
  for (const [no, o] of orders) {
    const m = sIdx.get(no);
    if (!m) { notUploaded.push({ no, file: o.file, n: o.lines.size }); continue; }
    let bad = 0;
    const O = [...o.lines.values()].sort((x, y) => x.seq - y.seq);
    const S = [...m.values()].map((arr) => arr[0]).sort((x, y) => (x.seq ?? 0) - (y.seq ?? 0));
    const al = ckAlign(O, S);
    const onlyO = al.filter((p) => !p[1]).map((p) => p[0]), onlyS = al.filter((p) => !p[0]).map((p) => p[1]);
    const usedS = new Set();
    for (const [l, s] of al) {
      if (l && s) {
        const diffs = [], sim = ckNameSim(l.name, s.name), sameQty = ckSameNum(l.qty, s.qty);
        if (!sameQty) diffs.push(["수량 다름", `수량: 주문서 ${ckFmt(l.qty)} → 수주현황 ${ckFmt(s.qty)}`]);
        const known = l.itemCd && itemMap[l.itemCd];
        const codeOk = !!known && known === s.itemCd; // 기억한 S코드와 같으면 이름이 아예 달라도 맞는 것으로 본다
        if (codeOk) { /* 품명은 보지 않음 */ }
        else if (sim < CK_NAME_BAD) diffs.push(["품명 다름", `품명: 주문서 "${l.name}" → 수주현황 "${s.name}"`]);
        else if (sim < CK_NAME_LOOK) loose.push({ no, seq: l.seq, sseq: s.seq, o: l.name, s: s.name });
        if (known && s.itemCd && known !== s.itemCd) diffs.push(["품목코드 다름", `품목코드: 주문서 ${l.itemCd} 은 전에 ${known} 로 올렸는데 이번에는 ${s.itemCd} 입니다`]);
        if (opt.spec && !ckSameText(l.spec, s.spec)) diffs.push(["규격 다름", `규격: 주문서 "${l.spec}" → 수주현황 "${s.spec}"`]);
        if (opt.unit && !ckSameText(l.unit, s.unit)) diffs.push(["단위 다름", `단위: 주문서 ${l.unit} → 수주현황 ${s.unit}`]);
        if (opt.date && l.date !== s.date) diffs.push(["납기 다름", `납기: 주문서 ${l.date} → 수주현황 ${s.date}`]);
        if (opt.price && s.hasPrice && !ckSameNum(l.price, s.price)) diffs.push(["단가 다름", `단가: 주문서 ${l.price} → 수주현황 ${s.price}`]);
        if (diffs.length) { bad++; for (const [k, msg] of diffs) add("err", k, no, l.seq, msg, l, s); } else okCount++;
        if (sameQty && sim >= CK_NAME_BAD && l.itemCd && s.itemCd) pairs.push({ m: l.itemCd, s: s.itemCd, known: known || "" });
      } else if (l) {
        const moved = onlyS.find((x) => !usedS.has(x) && ckSameNum(l.qty, x.qty) && ckNameSim(l.name, x.name) >= CK_NAME_LOOK);
        if (moved) { usedS.add(moved); add("err", "순서 다름", no, l.seq, `주문서와 다른 자리에 올라가 있습니다 (수주현황 순번 ${moved.seq})`, l, moved); }
        else add("err", "빠짐", no, l.seq, "주문서에는 있는데 수주현황에 없습니다", l, null);
        bad++;
      }
    }
    for (const s of onlyS) if (!usedS.has(s)) { add("err", "남는 줄", no, s.seq, "수주현황에는 있는데 주문서 원본에 없는 줄입니다", null, s); bad++; }
    summary.push({ no, file: o.file, orderN: O.length, statusN: S.length, bad });
  }
  const noFile = [...sIdx.keys()].filter((no) => !orders.has(no)).map((no) => ({ no, n: [...sIdx.get(no).values()].flat().length }));
  issues.sort((a, b) => a.no.localeCompare(b.no) || (a.seq ?? 0) - (b.seq ?? 0));
  return { issues, okCount, loose, pairs, summary, noFile, notUploaded, dupFiles, statusN: status.lines.length };
}
const ckFmt = (n) => (n === null || n === undefined ? "(없음)" : Number(n).toLocaleString("en-US", { maximumFractionDigits: 6 }));

/* ------------------------------------------------------------------ 화면 */
const ck$ = (id) => document.getElementById(id);
function ckOpts() {
  const o = {};
  document.querySelectorAll("[data-opt]").forEach((el) => { o[el.dataset.opt] = el.checked; });
  return o;
}
const CK_MAP_KEY = "ck_item_map_v1";
function ckLoadMap() { try { return JSON.parse(localStorage.getItem(CK_MAP_KEY) || "{}"); } catch (e) { return {}; } }
function ckSaveMap(m) { try { localStorage.setItem(CK_MAP_KEY, JSON.stringify(m)); } catch (e) { /* 저장 불가 */ } }
function ckToast(msg) { const t = ck$("toast"); t.textContent = msg; t.classList.add("show"); setTimeout(() => t.classList.remove("show"), 2500); }

async function ckAddFiles(fileList) {
  const { files, bad } = await ppExpand(fileList); // ZIP은 풀어서 안의 엑셀·PDF로 (js/poprint.js)
  for (const file of files) {
    if (/\.pdf$/i.test(file.name)) { const msg = await ppAddPdf(file); if (msg) bad.push(msg); continue; }
    if (!/\.xlsx?$/i.test(file.name)) { bad.push(`${file.name}: 엑셀·PDF·ZIP 파일이 아님`); continue; }
    const r = await ckReadFile(file);
    if (r.kind === "status") { ckState.status = r; if (!ckState.mail || ckState.mail.state === "err") setTimeout(ckCheckMail, 0); }
    else if (r.kind === "order") { ckState.orders = ckState.orders.filter((o) => o.name !== r.name); ckState.orders.push(r); }
    else bad.push(`${r.name}: ${r.msg}`);
  }
  ck$("badFiles").innerHTML = bad.map((b) => `<div class="warn">⚠ ${ckEsc(b)}</div>`).join("");
  ppRender();
  ckRender();
}

/** 메일 첨부 주문서 중 끌어다 놓은 원본에 없는 주문번호만 비교에 더한다 (같은 주문번호가 여러 메일이면 최근 메일 것) */
function ckMailOrders() {
  const m = ckState.mail; if (!m || !m.orders) return [];
  const have = new Set(ckState.orders.flatMap((o) => o.lines.map((l) => l.no))), owner = new Map(), out = [];
  for (const o of m.orders) { // 최근 메일 순
    const keep = o.lines.filter((l) => !have.has(l.no) && (owner.get(l.no) || o.name) === o.name);
    keep.forEach((l) => owner.set(l.no, o.name));
    if (keep.length) out.push({ ...o, lines: keep });
  }
  return out;
}
function ckMailHtml() {
  const m = ckState.mail, days = ckMailDays();
  const lw = ckLastWeek(), lwTo = new Date(lw.to); lwTo.setDate(lwTo.getDate() - 1);
  const btn = `<button class="sm pri" id="btnWeek">🗓 지난주 PO 점검 (${ckYmd(lw.from)}~${ckYmd(lwTo)})</button> <button class="sm" id="btnMail">📧 메일 확인</button> 최근 <input type="number" id="mailDays" min="1" max="60" value="${days}" style="width:52px"> 일 받은 메일`;
  if (!m) return `${btn} <span class="mut">— 수주현황을 넣으면 받은 편지함의 주문서 첨부도 자동으로 봅니다 (이 PC의 메일 작성기 프로그램이 켜져 있어야 함)</span>`;
  if (m.state === "busy") return `${btn} <span class="mut">⏳ ${ckEsc(m.msg)}</span>`;
  if (m.state === "err") return `${btn} <span class="warn" style="display:inline">⚠ ${ckEsc(m.msg)}</span>`;
  const nNo = new Set(m.orders.flatMap((o) => o.lines.map((l) => l.no))).size;
  if (m.week) { const t = new Date(m.week.to); t.setDate(t.getDate() - 1); return `${btn} <span class="chip on" style="margin-top:0">🗓 지난주 ${ckYmd(m.week.from)}~${ckYmd(t)} · 메일 ${m.nMail}통 · 주문서 첨부 ${m.orders.length}개 (주문 ${nNo}건)</span> <span class="mut">${ckEsc(m.at)} 기준</span>`; }
  return `${btn} <span class="chip on" style="margin-top:0">📧 메일 ${m.nMail}통 · 주문서 첨부 ${m.orders.length}개 (주문 ${nNo}건)</span> <span class="mut">${ckEsc(m.at)} 기준 · 최근 ${m.days}일</span>`;
}
function ckMailDays() { const v = parseInt(localStorage.getItem(CK_MAIL_KEY) || "7", 10); return v > 0 ? v : 7; }
const CK_LOOPBACK = { targetAddressSpace: "loopback" };
async function ckFindBridge() {
  const local = /^(127\.0\.0\.1|localhost)$/.test(location.hostname) ? [location.origin] : [];
  const bases = [...new Set([...local, ...[8765, 8766, 8767, 8768, 8769].map((p) => "http://127.0.0.1:" + p)])];
  const one = async (base) => {
    const ctl = new AbortController(), t = setTimeout(() => ctl.abort(), 12000);
    try { const r = await fetch(base + "/api/ping", { signal: ctl.signal, cache: "no-store", ...CK_LOOPBACK }); const j = await r.json(); if (j && j.app === "mailmaker") return base; } finally { clearTimeout(t); }
    throw new Error("not mailmaker");
  };
  try { return await Promise.any(bases.map(one)); } catch { return null; }
}
const ckB64 = (b) => { const s = atob(b), u = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) u[i] = s.charCodeAt(i); return u.buffer; };
/** 받은 편지함에서 최근 며칠 메일의 엑셀 첨부를 받아 주문서(Order No·Seq·Qty)만 골라 둔다 */
/** 지난주(월 00:00 ~ 이번 주 월 00:00) 범위. 오늘이 월요일이면 바로 전 주 */
function ckLastWeek(now = new Date()) {
  const thisMon = new Date(now.getFullYear(), now.getMonth(), now.getDate() - ((now.getDay() + 6) % 7));
  const from = new Date(thisMon); from.setDate(from.getDate() - 7);
  return { from, to: thisMon, days: Math.ceil((now - from) / 86400000) + 1 };
}
const ckYmd = (d) => `${d.getMonth() + 1}/${d.getDate()}`;
async function ckCheckMail(week) {
  const range = week ? ckLastWeek() : null;
  const days = range ? range.days : ckMailDays();
  ckState.mail = { state: "busy", msg: "이 PC의 메일 작성기 프로그램에 연결하는 중..." }; ckRender();
  const base = await ckFindBridge();
  if (!base) { ckState.mail = { state: "err", msg: "메일을 못 봤습니다 — 이 PC의 메일 작성기 프로그램(MailMakerOutlook)이 꺼져 있거나 브라우저가 '로컬 네트워크 접근'을 막았습니다. 켜고/허용하고 📧 메일 확인을 다시 누르세요." }; ckRender(); return; }
  ckState.mail = { state: "busy", msg: `Outlook 받은 편지함에서 최근 ${days}일 메일을 보는 중... (메일이 많으면 조금 걸립니다)` }; ckRender();
  try {
    const r = await fetch(`${base}/api/order_mails?days=${days}`, { cache: "no-store", ...CK_LOOPBACK });
    const j = await r.json();
    if (!j.ok) throw new Error(j.error || "알 수 없는 오류");
    const orders = [];
    const inRange = (m) => { if (!range) return true; const d = new Date(m.received.replace(" ", "T")); return d >= range.from && d < range.to; };
    const mails = j.mails.filter(inRange);
    for (const mail of mails) for (const a of mail.attachments) {
      let x; try { x = await ckReadFile({ name: a.name }, ckB64(a.b64)); } catch (e) { continue; }
      if (x.kind !== "order" || !x.lines.length) continue;
      const tag = `📧 ${mail.received.slice(5)} ${a.name}`;
      x.lines.forEach((l) => { l.file = tag; });
      orders.push({ ...x, name: tag, mail: { subject: mail.subject, sender: mail.sender, received: mail.received, file: a.name } });
    }
    const t = new Date();
    ckState.mail = { state: "ok", days, nMail: mails.length, orders, week: range ? { from: range.from, to: range.to } : null, at: `${t.getMonth() + 1}/${t.getDate()} ${String(t.getHours()).padStart(2, "0")}:${String(t.getMinutes()).padStart(2, "0")}` };
  } catch (e) { ckState.mail = { state: "err", msg: "메일을 못 봤습니다 — " + (e.message || e) + " (클래식 Outlook이 켜져 있는지 확인하세요)" }; }
  ckRender();
}

/** 지난주 PO 목록: 메일로 받은 주문번호마다 받은 때·보낸 사람·공장·줄 수·수량, 수주현황에 올렸는지 */
function ckWeekRows() {
  const m = ckState.mail; if (!m || m.state !== "ok" || !m.week) return null;
  const st = ckState.status, sCount = new Map();
  if (st) for (const l of st.lines) sCount.set(l.no, (sCount.get(l.no) || 0) + 1);
  const by = new Map();
  for (const o of m.orders) for (const l of o.lines) {   // 최근 메일 순이라 처음 본 메일을 그 주문의 메일로
    let x = by.get(l.no);
    if (!x) { x = { no: l.no, fac: l.no.slice(0, 2), mail: o.mail, seqs: new Set(), qty: 0 }; by.set(l.no, x); }
    if (x.mail !== o.mail) continue;
    if (!x.seqs.has(l.seq)) { x.seqs.add(l.seq); x.qty += l.qty || 0; }
  }
  return [...by.values()].map((x) => {
    const n = x.seqs.size, s = sCount.get(x.no) || 0;
    const state = !st ? "수주현황 없음" : s === 0 ? "안 올림" : s < n ? "일부만" : "올림";
    return { ...x, n, s, state };
  }).sort((a, b) => (a.state === "안 올림" ? 0 : a.state === "일부만" ? 1 : 2) - (b.state === "안 올림" ? 0 : b.state === "일부만" ? 1 : 2) || a.mail.received.localeCompare(b.mail.received));
}
function ckWeekHtml() {
  const rows = ckWeekRows(); if (!rows) return "";
  const m = ckState.mail, t = new Date(m.week.to); t.setDate(t.getDate() - 1);
  if (!rows.length) return `<div class="box loosebox">지난주(${ckYmd(m.week.from)}~${ckYmd(t)}) 받은 편지함에서 주문서 첨부를 찾지 못했습니다.</div>`;
  const nNot = rows.filter((x) => x.state === "안 올림").length, nPart = rows.filter((x) => x.state === "일부만").length;
  const head = !ckState.status ? `<div class="verdict mid">🗓 지난주 받은 PO ${rows.length}건 <small>— 지난주 기간(${ckYmd(m.week.from)}~${ckYmd(t)})으로 뽑은 수주현황을 넣으면 올렸는지 바로 나옵니다</small></div>`
    : nNot || nPart ? `<div class="verdict bad">🗓 지난주 받은 PO ${rows.length}건 중 안 올림 ${nNot}건${nPart ? ` · 일부만 ${nPart}건` : ""}</div>`
    : `<div class="verdict good">✅ 지난주 받은 PO ${rows.length}건 모두 수주현황에 있습니다</div>`;
  const tag = (s) => (s === "올림" ? '<span class="tag grn">올림</span>' : s === "수주현황 없음" ? '<span class="mut">-</span>' : `<span class="tag red">${s}</span>`);
  return head + `<div class="tblwrap"><table class="res"><thead><tr><th>주문번호</th><th>공장</th><th>줄</th><th>수량 합계</th><th>수주현황</th><th>받은 때</th><th>보낸 사람</th><th>메일 제목</th></tr></thead><tbody>`
    + rows.map((x) => `<tr><td class="nw"><b>${ckEsc(x.no)}</b></td><td>${ckEsc(x.fac)}</td><td>${x.n}</td><td class="nw">${ckFmt(x.qty)}</td><td class="nw">${tag(x.state)}${x.state === "일부만" ? ` <span class="mut">${x.s}/${x.n}줄</span>` : ""}</td><td class="nw">${ckEsc(x.mail.received)}</td><td>${ckEsc(x.mail.sender)}</td><td>${ckEsc(x.mail.subject)}</td></tr>`).join("")
    + `</tbody></table></div><div class="btns"><button class="sm ok" id="btnWeekDl">📥 지난주 PO 목록 엑셀로 받기</button></div>`;
}
function ckWeekDownload() {
  const rows = ckWeekRows(); if (!rows || !rows.length) return;
  const m = ckState.mail, t = new Date(m.week.to); t.setDate(t.getDate() - 1);
  const ws = XLSX.utils.aoa_to_sheet([["주문번호", "공장", "줄 수", "수량 합계", "수주현황", "수주현황 줄", "받은 때", "보낸 사람", "메일 제목", "첨부"],
    ...rows.map((x) => [x.no, x.fac, x.n, x.qty, x.state, x.s, x.mail.received, x.mail.sender, x.mail.subject, x.mail.file])]);
  ws["!cols"] = [16, 6, 6, 12, 12, 10, 16, 20, 50, 30].map((w) => ({ wch: w }));
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "지난주 PO");
  const p = (d) => `${String(d.getMonth() + 1).padStart(2, "0")}${String(d.getDate()).padStart(2, "0")}`;
  XLSX.writeFile(wb, `지난주 PO 목록_${p(m.week.from)}-${p(t)}.xlsx`);
}
function ckRender() {
  const status = ckState.status, mailOrders = ckMailOrders(), orders = [...ckState.orders, ...mailOrders];
  if (ck$("mailRow")) { ck$("mailRow").innerHTML = ckMailHtml(); ckBindMail(); }
  if (ck$("weekBox")) { ck$("weekBox").innerHTML = ckWeekHtml(); const d = ck$("btnWeekDl"); if (d) d.onclick = ckWeekDownload; }
  const nOrderNo = new Set(orders.flatMap((o) => o.lines.map((l) => l.no))).size;
  ck$("chips").innerHTML =
    `<span class="chip ${orders.length ? "on" : ""}">주문서 원본 ${mailOrders.length ? `(메일 ${mailOrders.length}개 포함) ` : ""}${orders.length ? `${orders.length}개 (주문 ${nOrderNo}건, ${orders.reduce((a, o) => a + o.lines.length, 0)}줄)` : "아직 없음"}</span>` +
    `<span class="chip ${status ? "on" : ""}">수주현황 ${status ? `${ckEsc(status.name)} (${status.lines.length}줄)` : "아직 없음"}</span>`;
  ck$("drop").classList.toggle("has", !!(orders.length && status));
  const out = ck$("result");
  if (!status || !orders.length) {
    out.style.display = "none"; ckState.result = null;
    return;
  }
  const itemMap = ckLoadMap();
  const r = ckState.result = ckCompare(orders, status, Object.assign(ckOpts(), { itemMap }));
  // 수량·품명이 맞은 줄의 품목코드 짝(주문서 M코드 → 전산 S코드)을 기억해 두고, 다음에 다른 코드로 올라오면 알린다
  let learned = 0;
  for (const p of r.pairs) if (!itemMap[p.m]) { itemMap[p.m] = p.s; learned++; }
  if (learned) ckSaveMap(itemMap);
  ck$("mapInfo").textContent = `기억한 품목코드 ${Object.keys(itemMap).length}개` + (learned ? ` (이번에 ${learned}개 새로 기억)` : "");
  out.style.display = "";
  const errN = r.issues.length;
  let h = "";
  if (r.notUploaded.some((x) => x.file.startsWith("📧")))
    h += `<div class="verdict bad">📧 메일로 받은 주문 중 수주현황에 없는 것 ${r.notUploaded.filter((x) => x.file.startsWith("📧")).length}건 — 아래 빨간 상자를 확인하세요.</div>`;
  if (!errN && !r.notUploaded.length && !r.noFile.length)
    h += `<div class="verdict good">✅ 틀린 곳 없음 — 주문서 ${r.okCount}줄이 수주현황과 모두 같습니다.</div>`;
  else if (!errN)
    h += `<div class="verdict mid">🟡 비교한 ${r.okCount}줄은 모두 같습니다. 다만 아래에 비교하지 못한 주문이 있습니다.</div>`;
  else
    h += `<div class="verdict bad">❌ 확인할 곳 ${errN}건 <small>(같은 줄 ${r.okCount}줄)</small></div>`;

  const mailOf = new Map(mailOrders.map((o) => [o.name, o.mail]));
  const nuMail = r.notUploaded.filter((x) => mailOf.has(x.file)), nuFile = r.notUploaded.filter((x) => !mailOf.has(x.file));
  if (nuMail.length)
    h += `<div class="box" style="background:#fef2f2;border:1px solid #fca5a5"><b style="color:#b91c1c">📧 메일로 받았는데 수주현황에 없는 주문 ${nuMail.length}건</b> — 아직 안 올린 PO일 수 있습니다. 다른 날짜에 올렸다면 그날 수주현황에 있습니다 (수주현황을 메일 기간과 같게 뽑아 넣으면 정확합니다).` +
      `<table class="res"><thead><tr><th>주문번호</th><th>줄</th><th>받은 때</th><th>보낸 사람</th><th>메일 제목</th><th>첨부</th></tr></thead><tbody>` +
      nuMail.sort((a, b) => mailOf.get(b.file).received.localeCompare(mailOf.get(a.file).received)).map((x) => { const m = mailOf.get(x.file); return `<tr><td class="nw"><b>${ckEsc(x.no)}</b></td><td>${x.n}</td><td class="nw">${ckEsc(m.received)}</td><td>${ckEsc(m.sender)}</td><td>${ckEsc(m.subject)}</td><td class="mut">${ckEsc(m.file)}</td></tr>`; }).join("") + `</tbody></table></div>`;
  if (nuFile.length)
    h += `<div class="box warnbox"><b>수주현황에 없는 주문서 ${nuFile.length}건</b> — 아직 안 올렸거나, 다른 날·다른 회사 전산에 올린 주문입니다.<ul>` +
      nuFile.map((x) => `<li><b>${ckEsc(x.no)}</b> (${x.n}줄) <span class="mut">${ckEsc(x.file)}</span></li>`).join("") + `</ul></div>`;
  if (r.noFile.length)
    h += `<div class="box warnbox"><b>주문서 원본을 안 넣어서 비교 못 한 주문 ${r.noFile.length}건</b> — 원본 파일을 추가로 끌어다 놓으면 비교됩니다. (공장·중복 점검만 했습니다)<ul>` +
      r.noFile.map((x) => `<li><b>${ckEsc(x.no)}</b> (수주현황 ${x.n}줄)</li>`).join("") + `</ul></div>`;
  if (r.dupFiles.length)
    h += `<div class="box warnbox"><b>같은 주문번호가 여러 파일에 있습니다</b> — 먼저 넣은 파일만 썼습니다.<ul>${r.dupFiles.map((x) => `<li>${ckEsc(x)}</li>`).join("")}</ul></div>`;

  if (errN) {
    h += `<table class="res"><thead><tr><th>수주번호</th><th>순번</th><th>무엇이</th><th>내용</th><th>주문서 원본</th><th>수주현황</th></tr></thead><tbody>` +
      r.issues.map((x) => `<tr><td class="nw">${ckEsc(x.no)}</td><td>${x.seq ?? ""}</td><td class="nw"><span class="tag red">${ckEsc(x.kind)}</span></td><td>${ckEsc(x.msg)}</td>` +
        `<td class="mut">${x.o ? `${ckEsc(x.o.name)}<br>${ckFmt(x.o.qty)} ${ckEsc(x.o.unit)}` : ""}</td>` +
        `<td class="mut">${x.s ? `${ckEsc(x.s.name)}<br>${ckFmt(x.s.qty)} ${ckEsc(x.s.unit)} · 순번 ${x.s.seq} · 엑셀 ${x.s.row}행` : ""}${(x.kind === "품목코드 다름" || x.kind === "품명 다름") && x.o && x.o.itemCd && x.s.itemCd ? `<br><button class="sm" data-accept="${ckEsc(x.o.itemCd)}" data-code="${ckEsc(x.s.itemCd)}">${x.kind === "품명 다름" ? `같은 품목 맞음 (${ckEsc(x.s.itemCd)} 기억)` : "이번 코드가 맞음"}</button>` : ""}</td></tr>`).join("") + `</tbody></table>`;
  }
  if (r.loose.length)
    h += `<details class="box loosebox"><summary>품명이 꽤 달라 보이는 줄 ${r.loose.length}줄 — 수량이 같아 같은 품목으로 봤습니다. 눈으로 한 번 확인하세요 (눌러서 보기)</summary><table class="res"><thead><tr><th>수주번호</th><th>주문서 순번</th><th>주문서 품명</th><th>수주현황 순번</th><th>수주현황 품명</th></tr></thead><tbody>` +
      r.loose.map((x) => `<tr><td class="nw">${ckEsc(x.no)}</td><td>${x.seq}</td><td>${ckEsc(x.o)}</td><td>${x.sseq}</td><td>${ckEsc(x.s)}</td></tr>`).join("") + `</tbody></table></details>`;
  if (r.summary.length)
    h += `<h3>주문별 요약</h3><table class="res"><thead><tr><th>수주번호</th><th>주문서 줄</th><th>수주현황 줄</th><th>결과</th><th>파일</th></tr></thead><tbody>` +
      r.summary.map((x) => `<tr><td class="nw">${ckEsc(x.no)}</td><td>${x.orderN}</td><td>${x.statusN}</td><td>${x.bad ? `<span class="tag red">확인 ${x.bad}줄</span>` : `<span class="tag grn">같음</span>`}</td><td class="mut">${ckEsc(x.file)}</td></tr>`).join("") + `</tbody></table>`;
  ck$("resBody").innerHTML = h;
  ck$("btnDl").style.display = errN || nuMail.length ? "" : "none";
  document.querySelectorAll("[data-accept]").forEach((b) => b.addEventListener("click", () => {
    const m = ckLoadMap(); m[b.dataset.accept] = b.dataset.code; ckSaveMap(m); ckRender(); ckToast("기억했습니다. 다음부터 이 품목은 이 코드면 맞는 것으로 봅니다");
  }));
}

function ckDownload() {
  const r = ckState.result; if (!r) return;
  const rows = [["수주번호", "순번", "무엇이", "내용", "주문서 품명", "주문서 수량", "수주현황 품명", "수주현황 수량", "수주현황 엑셀 행"]];
  for (const x of r.issues) rows.push([x.no, x.seq, x.kind, x.msg, x.o ? x.o.name : "", x.o ? x.o.qty : "", x.s ? x.s.name : "", x.s ? x.s.qty : "", x.s ? x.s.row : ""]);
  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws["!cols"] = [16, 6, 12, 60, 30, 10, 30, 10, 8].map((w) => ({ wch: w }));
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "확인할 곳");
  const mailOf = new Map(ckMailOrders().map((o) => [o.name, o.mail])), nu = r.notUploaded.filter((x) => mailOf.has(x.file));
  if (nu.length) {
    const w2 = XLSX.utils.aoa_to_sheet([["주문번호", "줄 수", "받은 때", "보낸 사람", "메일 제목", "첨부"], ...nu.map((x) => { const m = mailOf.get(x.file); return [x.no, x.n, m.received, m.sender, m.subject, m.file]; })]);
    w2["!cols"] = [16, 6, 16, 20, 50, 30].map((w) => ({ wch: w })); XLSX.utils.book_append_sheet(wb, w2, "메일에만 있는 주문");
  }
  XLSX.writeFile(wb, "수주 확인 결과.xlsx");
}

function ckBindMail() {
  const b = ck$("btnMail"), d = ck$("mailDays");
  if (b) b.onclick = () => { if (!ckState.mail || ckState.mail.state !== "busy") ckCheckMail(); };
  const w = ck$("btnWeek"); if (w) w.onclick = () => { if (!ckState.mail || ckState.mail.state !== "busy") ckCheckMail(true); };
  if (d) d.onchange = () => { const v = Math.max(1, Math.min(60, parseInt(d.value, 10) || 7)); try { localStorage.setItem(CK_MAIL_KEY, String(v)); } catch (e) { /* 저장 불가 */ } d.value = v; };
}
function initCheck() {
  try { const saved = JSON.parse(localStorage.getItem(CK_OPT_KEY) || "{}"); document.querySelectorAll("[data-opt]").forEach((el) => { if (el.dataset.opt in saved) el.checked = !!saved[el.dataset.opt]; }); } catch (e) { /* 저장값 없음 */ }
  document.querySelectorAll("[data-opt]").forEach((el) => el.addEventListener("change", () => {
    try { localStorage.setItem(CK_OPT_KEY, JSON.stringify(ckOpts())); } catch (e) { /* 저장 불가 */ }
    ckRender();
  }));
  const drop = ck$("drop"), inp = ck$("files");
  drop.addEventListener("click", () => inp.click());
  inp.addEventListener("change", () => { ckAddFiles([...inp.files]); inp.value = ""; });
  ["dragenter", "dragover"].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add("over"); }));
  ["dragleave", "drop"].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove("over"); }));
  drop.addEventListener("drop", (e) => ckAddFiles([...e.dataTransfer.files]));
  window.addEventListener("dragover", (e) => e.preventDefault());
  window.addEventListener("drop", (e) => e.preventDefault());
  ck$("btnClear").addEventListener("click", () => { ckState.orders = []; ckState.status = null; ckState.mail = null; ck$("badFiles").innerHTML = ""; ckRender(); ckToast("비웠습니다"); });
  ck$("btnDl").addEventListener("click", ckDownload);
  ck$("btnMapClear").addEventListener("click", () => { if (confirm("기억한 품목코드 짝을 모두 지울까요?")) { ckSaveMap({}); ckRender(); ck$("mapInfo").textContent = "기억한 품목코드 0개"; ckToast("지웠습니다"); } });
  ck$("mapInfo").textContent = `기억한 품목코드 ${Object.keys(ckLoadMap()).length}개`;
  ckRender();
}
