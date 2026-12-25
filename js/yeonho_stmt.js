/* 연호 거래명세서 → 반장님 재고리스트 · 입고 파일 (엑셀 양식 '연호 입고 · 반장님 재고리스트'의 매크로를 브라우저에서)
   규칙 (1214 양식 파일로 확인: 재고 리스트 106줄 · 연호입고 117줄 모두 같음)
   - 거래명세서: 'No.' · '품명 및 규격' · '수량' · '비고' 머리줄이 페이지마다 반복. 비고의 F2/F5가 공장, 'F2(긴급)'도 F2.
   - 재고 리스트: 품목명(거래명세서 그대로)별 수량 합계, 이름 순. 터미널 품목은 「박스단위 / 박스수」(예 55,000 / 4B).
   - 입고 파일: 공장·ITEM CD별 합계, 공장(1060→1150) 다음 ITEM NM 순. 열 = 비 고(수주처 코드) | ITEM CD | MAKER(연호) | 열1(업체코드 3840) | ITEM NM | 요청 | 입고수량.
   - 이름 짝: YH_MATCH [대아 품목명△, 거래명세서 품명, ITEM CD] (양식의 '연호매칭' 시트) → 없으면 YH_CODE(연호 발주 마스터)의 ITEM CD.
   파일은 PC 밖으로 나가지 않는다. */
"use strict";
const YH_MATCH = [["12507HS-08L WHT","12507HS-08L","M020-006803"],["12507HS-10L","12507HS-10L","M020-006811"],["12507TS","12507TS","M030-003940"],["12536TS-E1","12536TS-E1","M030-003701"],["15001HS-03P WHT","15001HS-03","M020-006591"],["15001HS-05P WHT","15001HS-05","M020-006590"],["15001TS","15001TS","M030-02680"],["20003HS-24","20003HS-24","M020-006896"],["20003HS-28","20003HS-28","M020-006894"],["20003RT-H12 BLU","20003RT-H12(BL)","M050-009141"],["20003RT-H14 BLU","20003RT-H14(BL)","M050-009140"],["20003TS","20003TS","M030-003941"],["25045HP-02B","25045HP-02B","M020-006849"],["25045HP-03A","25045HP-03A","M020-006866"],["25045HP-03A GRN","25045HP-03A(GN)","M020-006858"],["25045HP-03AZ","25045HP-03AZ","M020-006902"],["25045HP-03B BLU","25045HP-03B(BL)","M020-006851"],["25045HP-03B GRN","25045HP-03B(GR)","M020-006850"],["25045HP-03B RED","25045HP-03B(RE)","M020-006852"],["25045HP-04A","25045HP-04A","M020-006854"],["25045HP-04B","25045HP-04B","M020-006855"],["25045HP-04B YEL","25045HP-04B(YE)","M020-006875"],["25045HP-05A","25045HP-05A","M020-006871"],["25045HP-05A BLK","25045HP-05A(BK)","M020-006885"],["25045HP-05AZ","25045HP-05AZ","M020-006901"],["25045HP-05B","25045HP-05B","M020-006856"],["25045HP-06A","25045HP-06A","M020-006887"],["25045HP-06B","25045HP-06B","M020-006869"],["25045HP-07 BLU","25045HP-07(BL)","M020-006862"],["25045HP-07A","25045HP-07A","M020-006861"],["25045HP-07B","25045HP-07B","M020-006859"],["25045HP-10A","25045HP-10A","M020-006889"],["25045HP-10AZ","25045HP-10AZ","M020-006903"],["25045TP","25045TP","M030-000631"],["25045TS","25045TS","M030-000630"],["25045TS-S","25045TS-S","M030-000632"],["25048HS-02","25048HS-02","M020-000820"],["25048HS-03","25048HS-03","M020-000802"],["25048HS-03 BLU","25048HS-03(BL)","M020-000804"],["25048HS-03 GRN","25048HS-03(GR)","M020-000805"],["25048HS-03 RED","25048HS-03(RE)","M020-000806"],["25048HS-03 VIO","25048HS-03(VI)","M020-000811"],["25048HS-03 YEL","25048HS-03(YE)","M020-000816"],["25048HS-04","25048HS-04","M020-000808"],["25048HS-04 BLU","25048HS-04(BL)","M020-000807"],["25048HS-04 YEL","25048HS-04(YE)","M020-000812"],["25048HS-05 YEL","25048HS-05(YE)","M020-000809"],["25048HS-05P WHT","25048HS-05","M020-000810"],["25048HS-06P WHT (2.5mm pitch W-To-W,M)","25048HS-06","M020-000817"],["25048HS-07","25048HS-07","M020-000814"],["25086HS-H04","25086HS-H04","M020-000840"],["60008TS(M)","60008TS(M)","M030-001862"],["65001TS","65001TS","M030-001380"],["65001TS-S","65001TS-S","M030-001381"],["70001HS-02RT","70001HS-02RT(RE)","M050-007330"],["70001HS-04A","70001HS-04A","M020-001880"],["90017TS-43L","90017TS-43L","M030-006160"],["ISO-08P BLACK-Ⅱ(60008HS-08B)","60008HS-08B(BK)","M020-002930"],["SMH200-02H","SMH200-02H","M020-004063"],["SMH200-02HRT RED","SMH200-02HRT(RE)","M050-009006"],["SMH200-03H BLK","SMH200-03H(BK)","M020-004079"],["SMH200-03H BLU","SMH200-03H(BL)","M020-004075"],["SMH200-03H RED","SMH200-03H(RE)","M020-004076"],["SMH200-03H WHT","SMH200-03H","M020-004072"],["SMH200-03HRT RED","SMH200-03HRT(RE)","M020-004071"],["SMH200-03P","SMH200-03","M020-004080"],["SMH200-03P YELLOW","SMH200-03(YE)","M020-004100"],["SMH200-04H","SMH200-04H","M020-004102"],["SMH200-04H BLK","SMH200-04H(BK)","M020-004064"],["SMH200-04H BLU","SMH200-04H(BL)","M020-004104"],["SMH200-04HRT RED","SMH200-04HRT(RE)","M020-004105"],["SMH200-05H","SMH200-05H","M020-008005"],["SMH200-05H BLK","SMH200-05H(BK)","M020-008011"],["SMH200-05H BLU","SMH200-05H(BL)","M020-008000"],["SMH200-05H RED","SMH200-05H(RE)","M020-008004"],["SMH200-05H YEL","SMH200-05H(YE)","M020-008010"],["SMH200-05HRT RED","SMH200-05HRT(RE)","M050-009000"],["SMH200-05PR3 BLK","SMH200-05PR3(BK)","M020-004067"],["SMH200-05PR3 RED","SMH200-05PR3(RE)","M020-004066"],["SMH200-05PR3 WHT","SMH200-05PR3","M020-004065"],["SMH200-05PRZ","SMH200-05PRZ","M020-008007"],["SMH200-06H","SMH200-06H","M020-008020"],["SMH200-06H BLU","SMH200-06H(BL)","M020-008021"],["SMH200-06H RED","SMH200-06H(RE)","M020-008022"],["SMH200-06HRT RED","SMH200-06HRT(RE)","M050-009010"],["SMH200-07H BLU","SMH200-07H(BL)","M020-004113"],["SMH200-07H GRY","SMH200-07H(BL)","M020-004119"],["SMH200-07H WHT","SMH200-07H","M020-004114"],["SMH200-07HRT RED","SMH200-07HRT(RE)","M020-004115"],["SMH200-08H BLU","SMH200-08H(BL)","M020-004101"],["SMH200-08H WHT","SMH200-08H","M020-004121"],["SMH200-08HRT RED","SMH200-08HRT(RE)","M020-004122"],["SMH200-09H","SMH200-09H","M020-006042"],["SMH200-09H BLU","SMH200-09H(BL)","M020-006046"],["SMH200-09HRT RED","SMH200-09HRT(RE)","M020-006043"],["SMH200-09P","SMH200-09","M020-006045"],["SMH200-10H","SMH200-10H","M020-008040"],["SMH200-10HRT RED","SMH200-10HRT(RE)","M050-009020"],["SMH200-10P","SMH200-10","M020-004140"],["SMH200-11H","SMH200-11H","M020-008070"],["SMH200-11HRT RED","SMH200-11HRT(RE)","M050-009025"],["SMH200-12H","SMH200-12H","M020-008071"],["SMH200-12HRT(RED)","SMH200-12HRT(RE)","M050-009026"],["SMH200-13H BLU","SMH200-13H(BL)","M020-004158"],["SMH200-13H WHT","SMH200-13H","M020-008050"],["SMH200-13HRT RED","SMH200-13HRT(RE)","M050-009030"],["SMH200-14HRT RED","SMH200-14HRT(RE)","M050-009040"],["SMH200-15H","SMH200-15H","M020-008074"],["SMH200-15HRT RED","SMH200-15HRT(RE)","M050-009041"],["SMH200-H03PR","SMH200-H03PR","M020-004077"],["SMH200-H03PR BLK","SMH200-H03PR(BK)","M020-010053"],["SMH200-H03PR RED","SMH200-H03PR(RE)","M020-010052"],["SMH200-H04H3","SMH200-H04H3","M020-008083"],["SMH200-H04PR","SMH200-H04PR","M020-004078"],["SMH200-H05H3","SMH200-H05H3","M020-008097"],["SMH200-H05H3 BLK","SMH200-H05H3(BK)","M020-008098"],["SMH200-H05H3 RED","SMH200-H05H3(RE)","M020-008099"],["SMH200-H05PR","SMH200-H05PR","M020-010045"],["SMH200-H05PR BLK","SMH200-H05PR","M020-010030"],["SMH200-H05PR RED","SMH200-H05PR(RE)","M020-010040"],["SMH200-H06PR","SMH200-H06PR","M020-010060"],["SMH200-H06PR RED","SMH200-H06PR(RE)","M020-010047"],["SMH200-H09PR","SMH200-H09PR","M020-010001"],["SMH200-H11PR","SMH200-H11PR","M020-004149"],["SMH200-H13PR2 BLU","SMH200-H13PR2(BL)","M020-004159"],["SMH200-H14H3","SMH200-H14H3","M020-008093"],["SMH200-H15H3","SMH200-H15H3","M020-008094"],["SMH200-H15PR WHT","SMH200-H15PR","M020-004171"],["SMH250-02L","SMH250-02L","M020-004175"],["SMH250-03L","SMH250-03L","M020-004186"],["SMH250-03L RED","SMH250-03L(RE)","M020-004188"],["SMH250-04L","SMH250-04L","M020-004195"],["SMH250-05L","SMH250-05L","M020-004200"],["SMH250-06L","SMH250-06L","M020-004230"],["SMH250-07L","SMH250-07L","M020-004250"],["SMH250-09L","SMH250-09L","M020-004300"],["SMH250-09L RED","SMH250-09L(RE)","M020-004301"],["SMH250-10 BLK","SMH250-10(BK)","M020-004317"],["SMH250-10L","SMH250-10L","M020-004312"],["SMH250-13L","SMH250-13L","M020-004320"],["SMH250J-02RT RED","SMH250J-02RT(RE)","M050-004186"],["SMH250J-03RT(RED)","SMH250J-03RT(RE)","M020-004187"],["SMH250J-04RT(RED)","SMH250J-04RT(RE)","M020-004196"],["SMH250J-05RT(RED)","SMH250J-05RT(RE)","M020-004220"],["SMH250J-06RT(RED)","SMH250J-06RT(RE)","M020-004240"],["SMH250J-07RT(RED)","SMH250J-07RT(RE)","M020-004251"],["SMH250J-09RT(RED)","SMH250J-09RT(RE)","M020-004310"],["SMH250J-10RT RED","SMH250J-10RT(RE)","M050-009110"],["SMH250J-13RT RED","SMH250J-13RT(RE)","M050-009105"],["SMH420-06BZ WHT","SMH420-06BZ","M020-009011"],["SMH420-10B","SMH420-10B","M020-006872"],["SMH420-10 WHT","SMH420-10","M020-006876"],["SMH420-H03BR2 RED","SMH420-H03BR2(RE)","M050-009130"],["SMH420-H05BR RED","SMH420-H05BR(RE)","M050-003630"],["SMH600-03D YEL","SMH600-03D(YE)","M020-004370"],["SMH600-03D(NC)","SMH600-03D(NC)","M020-004371"],["SMH600-03DRT RED","SMH600-03DRT(RE)","M050-009120"],["SMT420-B","SMT420-B","M030-002301"],["SMW200-02","SMW200-02","M040-000505"],["SMW200-06","SMW200-06","M040-000503"],["SMW200-H03G","SMW200-H03G","M040-000502"],["SMW250-05","SMW250-05","M050-009200"],["YBAT 200","YBAT200","M030-003480"],["YBH200-03","YBH200-03","M020-005144"],["YBH200-06P","YBH200-06","M020-005153"],["YBH200-08","YBH200-08","M020-005155"],["YBH200-14","YBH200-14","M020-005151"],["YBNH200-04","YBNH200-04","M020-005156"],["YBNH200-07","YBNH200-07","M020-005159"],["YBNH250-05","YBNH250-05","M020-005175"],["YBNH250-07P","YBNH250-07","M020-006070"],["YBNH250-10","YBNH250-10","M020-005119"],["YBNH250-13P","YBNH250-13","M020-005200"],["YBNT250","YBNT250","M030-003490"],["YBST200","YBST200","M030-003500"],["YDH236-01 B1 BLU","YDH236-01B1(BL)","M020-005238"],["YDH236-01 RED","YDH236-01(RE)","M020-005220"],["YDH236-02","YDH236-02(W)","M020-005237"],["YDH236-H02E WHT (YEONHO)","YDH236-H02E","M020-006941"],["YDH236-H02ERT RED","YDH236-H02ERT(RE)","M020-007000"],["YDT-200C","YDT200-C","M030-003532"],["YDT-200C1","YDT200-C1","M030-003534"],["YDT-236 MSB","YDT236(M)SB","M030-003537"],["YDT-236 SSB (YEONHO)","YDT236(S)SB","M030-003538"],["YH396-02JR","YH396-02JR","M020-006003"],["YH396-02JRT","YH396-02JRT(RE)","M050-007341"],["YH396-02V","YH396-02V","M020-005315"],["YH396-03BR","YH396-03BR","M020-006007"],["YH396-03JR","YH396-03JR","M020-005338"],["YH396-03JR BLK","YH396-03JR(BK)","M020-005433"],["YH396-03JR BLU","YH396-03JR(BL)","M020-005336"],["YH396-03JR ORG","YH396-03JR(OR)","M020-005434"],["YH396-03JR VIO","YH396-03JR(VI)","M020-005435"],["YH396-03JR YEL","YH396-03JR(YE)","M020-005346"],["YH396-03JRT","YH396-03JRT(RE)","M050-009200"],["YH396-03V","YH396-03V","M020-005330"],["YH396-03V BLU","YH396-03V(BL)","M020-005334"],["YH396-03VR","YH396-03VR","M020-006006"],["YH396-03VRT RED","YH396-03VRT(RE)","M050-007334"],["YH396-04JR WHT","YH396-04JR","M020-005354"],["YH396-04JRT","YH396-04JRT(RE)","M050-009201"],["YH396-05JR","YH396-05JR","M020-005343"],["YH396-05JRT","YH396-05JRT(RE)","M020-005344"],["YH396-05V","YH396-05V","M020-005340"],["YH396-05V BLU","YH396-05V(BL)","M020-005341"],["YH396-05VR","YH396-05VR","M020-006000"],["YH396-05VR BLU","YH396-05VR(BL)","M020-006015"],["YH396-05VR RED","YH396-05VR(RE)","M020-000691"],["YH396-05VRT","YH396-05VRT(RE)","M050-007440"],["YH396-08V","YH396-08V","M020-004207"],["YH396-09JR","YH396-09JR","M020-005355"],["YH396-09JRT","YH396-09JRT(RE)","M050-009129"],["YH396-09VR","YH396-09VR","M020-006004"],["YH396-09VRT RED","YH396-09VRT(RE)","M050-000694"],["YH396-11JR","YH396-11JR","M020-005350"],["YH396-11JRT","YH396-11JRT(RE)","M050-009211"],["YH396-15VR WHT","YH396-15VR","M020-000693"],["YH396-15VRT RED","YH396-15VRT(RE)","M050-000696"],["YH396-H03LR","YH396-H03LR","M020-005339"],["YH396-H05PL","YH396-H05PL","M020-006016"],["YH396-H05PR(RED)","YH396-H05PR(RE)","M050-009210"],["YH396-H09PL WHT","YH396-H09PL","M020-006022"],["YH396-H09PR RED","YH396-H09PR(RE)","M050-009216"],["YHL500-02B WHT","YHL500-02B","M020-007101"],["YHL500-02BRT RED","YHL500-02BRT(RE)","M050-016040"],["YHL500-03B WHT","YHL500-03B","M020-007102"],["YHL500-03BRT RED","YHL500-03BRT(RE)","M050-016043"],["YHL500-04B WHT","YHL500-04B","M020-007103"],["YHL500-04BRT RED","YHL500-04BRT(RE)","M050-016042"],["YHL500-05B WHT","YHL500-05B","M020-007104"],["YHL500-05BRT RED","YHL500-05BRT(RE)","M050-016044"],["YPT-018M","YPT018(M)","M030-003550"],["YRT-110-05(S)E","YRT110-05(S)E","M030-003570"],["YRT110-SSL","YRT110-SSL","M030-003581"],["YRT205-05(S)E","YRT205-05(S)E","M030-003612"],["YST025-L","YST025L","M030-003630"],["YST-025L3","YST025L3","M030-003631"],["YST-200","YST200","M030-003640"],["YST-200-CRT","YST200-CRT","M030-003645"],["YST200-H3","YST200-H3","M030-003646"],["YT396B-RT","YT396B-RT","M030-003790"],["YT396C-RT","YT396C-RT","M030-003791"],["YT396J","YT396(J)","M030-003670"],["YT396P","YT396P","M030-003671"],["SMW600-03D(YE)","SMW600-03D(YE)","M020-003689"],["YH396-10JR","YH396-10JR","M020-016069"]];
const YS_FAC = { F1: 1010, F2: 1060, F5: 1150 }, YS_VCODE = 3840;
const YS = { items: [], date: null, file: "" };
const ysT = (v) => String(v == null ? "" : v).replace(/[\s\u00a0]+/g, " ").trim();
const ysK = (v) => ysT(v).replace(/\s+/g, "").toUpperCase();

function ysMatch() {
  const m = new Map();
  for (const [a, b, c] of YH_MATCH) if (!m.has(ysK(b))) m.set(ysK(b), { nm: ysT(a), cd: ysT(c) });
  if (typeof YH_CODE === "object") for (const [cd, n] of Object.entries(YH_CODE)) if (!m.has(ysK(n))) m.set(ysK(n), { nm: ysT(n), cd });
  return m;
}
function ysBox() { const m = new Map(); if (typeof YH_TERMINAL === "object") for (const [cd, , box] of YH_TERMINAL) m.set(ysT(cd), +box || 0); return m; }

// 거래명세서 읽기 (원본 .xls/.xlsx 그대로 또는 양식 파일의 '거래명세서' 시트)
function ysRead(wb) {
  const names = wb.SheetNames.filter((n) => /거래\s*명세/.test(n));
  const items = []; let date = null;
  for (const sn of names.length ? names : wb.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: true, defval: null });
    let col = null;
    for (const r of rows) {
      for (const v of r) if (v instanceof Date && !isNaN(v) && (!date || v > date)) date = v;
      const h = r.map(ysK), cNo = h.findIndex((x) => /^NO\.?$/.test(x)), cNm = h.findIndex((x) => x.includes("품명"));
      if (cNo >= 0 && cNm >= 0) { col = { no: cNo, nm: cNm, q: h.findIndex((x) => x === "수량"), bg: h.findIndex((x) => x.startsWith("비고")) }; continue; }
      if (!col || col.q < 0) continue;
      const no = r[col.no], q = typeof r[col.q] === "number" ? r[col.q] : Number(String(r[col.q] || "").replace(/,/g, ""));
      if (!(typeof no === "number" || /^\d+$/.test(ysT(no))) || !ysT(r[col.nm]) || !isFinite(q) || !q) continue;
      const bg = col.bg >= 0 ? ysT(r[col.bg]) : "", f = (bg.toUpperCase().match(/F\d/) || [""])[0];
      items.push({ name: ysT(r[col.nm]), qty: q, fac: f, note: bg });
    }
  }
  return { items, date };
}

function ysStock() {
  const m = ysMatch(), bx = ysBox(), agg = new Map();
  for (const it of YS.items) agg.set(it.name, (agg.get(it.name) || 0) + it.qty);
  return [...agg.keys()].sort().map((name) => { const q = agg.get(name), hit = m.get(ysK(name)), box = hit && bx.get(hit.cd);
    return { name, qty: q, box: box ? `${box.toLocaleString("en-US")} / ${+(q / box).toFixed(1)}B` : "" }; });
}
function ysInbound() {
  const m = ysMatch(), g = new Map(), miss = new Set();
  for (const it of YS.items) {
    const hit = m.get(ysK(it.name)); if (!hit) miss.add(it.name);
    const cd = hit ? hit.cd : "", nm = hit ? hit.nm : it.name, k = `${it.fac}|${cd || "?" + it.name}`;
    const o = g.get(k) || { fac: it.fac, cd, nm, qty: 0 }; o.qty += it.qty; g.set(k, o);
  }
  const fo = (f) => YS_FAC[f] || 9999;
  const rows = [...g.values()].sort((a, b) => fo(a.fac) - fo(b.fac) || (a.nm < b.nm ? -1 : a.nm > b.nm ? 1 : 0));
  return { rows, miss: [...miss] };
}

const ys2 = (n) => String(n).padStart(2, "0");
const ysMD = () => { const d = YS.date || new Date(); return ys2(d.getMonth() + 1) + ys2(d.getDate()); };
function ysStockWb() {
  const L = ysStock(), d = YS.date || new Date();
  const thin = { style: "thin", color: { rgb: "000000" } }, B = { top: thin, bottom: thin, left: thin, right: thin };
  const F = (sz, b) => ({ name: "맑은 고딕", sz, bold: !!b }), GR = { patternType: "solid", fgColor: { rgb: "F2F2F2" } };
  const ws = {}, put = (r, c, cell) => { ws[XLSX.utils.encode_cell({ r, c })] = cell; };
  put(0, 0, { t: "s", v: "연호", s: { font: F(16, 1) } });
  put(0, 1, { t: "s", v: `(${String(d.getFullYear()).slice(2)}-${ys2(d.getMonth() + 1)}-${ys2(d.getDate())})`, s: { font: F(16, 1) } });
  ["품목명△", "출고수량", "박스단위 / 박스수", "팔레트", "수량", "팔레트", "수량"].forEach((h, c) => put(1, c, { t: "s", v: h, s: { font: F(c === 2 ? 12 : 14, 1), border: B, alignment: { horizontal: "center", vertical: "center" }, ...(c === 2 ? { fill: GR } : {}) } }));
  const num = { font: F(14), border: B, alignment: { horizontal: "right", vertical: "center" }, numFmt: "#,##0" };
  L.forEach((x, i) => { const r = i + 2;
    put(r, 0, { t: "s", v: x.name, s: { font: F(14), border: B, alignment: { horizontal: "left", vertical: "center" } } });
    put(r, 1, { t: "n", v: x.qty, s: num });
    put(r, 2, { t: "s", v: x.box, s: { font: F(12, 1), border: B, fill: GR, alignment: { horizontal: "center", vertical: "center" } } });
    for (let c = 3; c < 7; c++) put(r, c, { t: "s", v: "", s: num }); });
  ws["!ref"] = `A1:G${L.length + 2}`;
  ws["!cols"] = [28.6, 15.6, 19, 11.6, 13, 13, 13].map((wch) => ({ wch }));
  ws["!rows"] = Array.from({ length: L.length + 2 }, (_, i) => ({ hpt: i < 2 ? 32.1 : 27.95 }));
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "재고 리스트");
  wb.Workbook = { Names: [{ Name: "_xlnm.Print_Titles", Sheet: 0, Ref: "'재고 리스트'!$1:$2" }] };
  return wb;
}
function ysInboundWb() {
  const { rows } = ysInbound(), font = { name: "맑은 고딕", sz: 11 };
  const aoa = [["비 고", "ITEM CD", "MAKER", "열1", "ITEM NM", "요청", "입고수량"]];
  for (const r of rows) aoa.push([YS_FAC[r.fac] || r.fac, r.cd, "연호", YS_VCODE, r.nm, r.qty, r.qty]);
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  for (const k of Object.keys(ws)) if (k[0] !== "!") ws[k].s = { font };
  ws["!cols"] = [8.1, 13.4, 10.4, 6.8, 21.3, 7.5, 11.3].map((wch) => ({ wch }));
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "연호입고");
  return wb;
}

function ysRender() {
  const box = document.getElementById("ysOut"); if (!box) return;
  if (!YS.items.length) { box.innerHTML = ""; return; }
  const S = ysStock(), I = ysInbound(), nf = YS.items.filter((x) => !x.fac), e = (s) => String(s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  const tot = YS.items.reduce((a, x) => a + x.qty, 0), byF = {};
  for (const r of I.rows) byF[r.fac || "공장 없음"] = (byF[r.fac || "공장 없음"] || 0) + 1;
  box.innerHTML = `<p class="ysum">거래명세서 <b>${YS.items.length}</b>줄 · 합계 <b>${tot.toLocaleString("en-US")}</b>EA → 재고 리스트 <b>${S.length}</b>품목 (터미널 ${S.filter((x) => x.box).length}) · 입고 파일 <b>${I.rows.length}</b>줄 (${Object.entries(byF).map(([f, n]) => `${f} ${n}`).join(" · ")})</p>`
    + (I.miss.length ? `<p class="ywarn">⚠ ITEM CD를 못 찾은 품목 ${I.miss.length}개: <b>${I.miss.map(e).join(", ")}</b> — 입고 파일에서 ITEM CD 칸이 비어 있으니 받은 뒤 채워 주세요.</p>` : "")
    + (nf.length ? `<p class="ywarn">⚠ 비고에 공장(F2·F5)이 없는 줄 ${nf.length}개: ${[...new Set(nf.map((x) => x.name))].map(e).join(", ")}</p>` : "")
    + `<div class="bar"><button id="ysDlS" class="pri">📋 반장님 재고리스트 받기</button><button id="ysDlI" class="pri">📥 입고 파일 받기</button><span class="muted">연호_재고리스트_${ysMD()}.xlsx · ${ysMD()} 연호.xlsx</span></div>`
    + `<details><summary>재고 리스트 미리 보기 (${S.length}품목)</summary><table class="ytb"><tr><th>품목명△</th><th>출고수량</th><th>박스단위 / 박스수</th></tr>${S.map((x) => `<tr><td>${e(x.name)}</td><td class="r">${x.qty.toLocaleString("en-US")}</td><td>${e(x.box)}</td></tr>`).join("")}</table></details>`
    + `<details><summary>입고 파일 미리 보기 (${I.rows.length}줄)</summary><table class="ytb"><tr><th>비 고</th><th>ITEM CD</th><th>ITEM NM</th><th>입고수량</th></tr>${I.rows.map((r) => `<tr${r.cd ? "" : ' class="miss"'}><td>${e(YS_FAC[r.fac] || r.fac)}</td><td>${e(r.cd)}</td><td>${e(r.nm)}</td><td class="r">${r.qty.toLocaleString("en-US")}</td></tr>`).join("")}</table></details>`;
  document.getElementById("ysDlS").onclick = () => XLSX.writeFile(ysStockWb(), `연호_재고리스트_${ysMD()}.xlsx`);
  document.getElementById("ysDlI").onclick = () => { if (I.miss.length && !confirm(`ITEM CD를 못 찾은 품목 ${I.miss.length}개가 빈칸으로 들어갑니다. 그래도 받을까요?`)) return; XLSX.writeFile(ysInboundWb(), `${ysMD()} 연호.xlsx`); };
}
async function ysTake(file) {
  const st = document.querySelector("#ysDrop .st"), box = document.getElementById("ysDrop");
  try {
    const r = ysRead(XLSX.read(await file.arrayBuffer(), { type: "array", cellDates: true }));
    if (!r.items.length) throw new Error("품목 줄을 찾지 못했습니다 (No. · 품명 및 규격 · 수량 머리줄이 있는 연호 거래명세서인지 확인)");
    Object.assign(YS, r, { file: file.name }); box.classList.remove("err"); box.classList.add("ok");
    st.innerHTML = `<b>${file.name.replace(/[&<>]/g, "")}</b> · 작성일자 ${YS.date ? YS.date.toLocaleDateString("ko-KR") : "없음(오늘 날짜로)"}`;
  } catch (e) { YS.items = []; box.classList.remove("ok"); box.classList.add("err"); st.textContent = "⚠ " + e.message; }
  ysRender();
}
function ysInit() {
  const box = document.getElementById("ysDrop"); if (!box) return;
  const inp = box.querySelector("input");
  inp.addEventListener("change", () => { if (inp.files[0]) ysTake(inp.files[0]); inp.value = ""; });
  box.addEventListener("dragover", (e) => { e.preventDefault(); box.classList.add("over"); });
  box.addEventListener("dragleave", () => box.classList.remove("over"));
  box.addEventListener("drop", (e) => { e.preventDefault(); box.classList.remove("over"); if (e.dataTransfer.files[0]) ysTake(e.dataTransfer.files[0]); });
}
if (typeof window !== "undefined") window.addEventListener("DOMContentLoaded", ysInit);
