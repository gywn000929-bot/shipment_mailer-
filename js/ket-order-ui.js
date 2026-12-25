/* KET 발주서 만들기 · 검사 화면 (ket-order.html). 계산은 ket-order.js.
   이 PC(localStorage)에만 기억: ket_order_pick_v1 = 발주 점검에서 넘어온 체크한 수주(js/order.js가 씀),
   ket_order_prev_v1 = 이전 발주서, ket_order_unit_v1 = 품목별 포장단위. */
"use strict";
const LS_KO_PICK = "ket_order_pick_v1", LS_KO_PREV = "ket_order_prev_v1", LS_KO_UNIT = "ket_order_unit_v1", KO_KEEP = 60;
const KO = { prev: [], units: {}, pick: null, items: null, chk: [], all: {} };

function koSave(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); return true; } catch (e) { toast("이 PC 브라우저에 기억하지 못했습니다. 다음에 다시 넣어 주세요."); return false; } }
// 이전 발주서로 기억 (같은 공장·접수일·차수면 새것으로 바꿈)
function koRemember(list) {
  const ids = new Set(list.map((s) => s.id));
  KO.prev = KO.prev.filter((p) => !ids.has(p.id)).concat(list.filter((s) => s.lines.length)).sort((a, b) => (b.recv || "").localeCompare(a.recv || "") || b.cha - a.cha || a.fac - b.fac).slice(0, KO_KEEP);
  koSave(LS_KO_PREV, KO.prev);
}
// 공장별 코드 · 안내문 · PO 날짜 모양: 가장 최근 발주서에서
function koTemplate(fac) {
  const p = KO.prev.filter((x) => x.fac === fac && x.codes.vc && x.codes.dc), notes = [...KO.prev].map((x) => x.notes || []).sort((a, b) => b.filter(Boolean).length - a.filter(Boolean).length)[0] || [];
  return p.length ? { codes: p[0].codes, pad: p[0].pad, notes } : null;
}
const koCodes = () => Object.fromEntries([1, 2].map((f) => [f, (koTemplate(f) || {}).codes]));

async function koRead(f) { return XLSX.read(new Uint8Array(await f.arrayBuffer()), { type: "array" }); }
async function koReadOrders(files) {
  const out = [];
  for (const f of files) {
    try {
      const wb = await koRead(f); let s = null;
      for (const sn of wb.SheetNames) { s = KetOrder.parseSheet(sheetRows(wb, sn), f.name); if (s) break; }
      out.push(s || { name: f.name, err: "발주서 표(자재번호 · 수량 · 납품요청일)를 찾지 못했습니다." });
    } catch (e) { console.error(e); out.push({ name: f.name, err: "파일을 열지 못했습니다. 엑셀에서 다시 저장해 넣어 보세요." }); }
  }
  return out;
}

function koRenderSrc() {
  $("koPrevList").innerHTML = KO.prev.map((p) => `<li><span><b>${esc(KetOrder.label(p))}</b> ${p.lines.length}줄 · 납품요청일 ${esc(p.due || "모름")}</span><button class="sm" data-del="${esc(p.id)}">지우기</button></li>`).join("") || "<li><span>아직 없음</span></li>";
  const n = Object.keys(KO.units).length;
  $("koUnitInfo").innerHTML = n ? `<li><span><b>${n.toLocaleString("en-US")}</b>품목의 포장단위를 기억하고 있습니다</span><button class="sm" id="koUnitDel">지우기</button></li>` : "<li><span>아직 없음</span></li>";
}

// 발주서 하나의 결과. made = 여기서 만든 것(수량 칸을 고칠 수 있음)
function koDocHtml(s, made) {
  if (s.err) return `<div class="koDoc"><h3>${esc(s.name)}</h3><p class="koRes bad">${esc(s.err)}</p></div>`;
  const r = KetOrder.check(s, KO.prev.concat(made ? [] : KO.chk.filter((x) => !x.err)), KO.units, koCodes()), bad = r.issues.filter((x) => x.lv === "bad"), warn = r.issues.filter((x) => x.lv === "warn");
  const noPrev = !KO.prev.concat(made ? [] : KO.chk.filter((x) => !x.err)).some((p) => KetOrder.isBefore(p, s));
  const id = (made ? "m" : "c") + s.id, unk = new Set(r.issues.filter((x) => x.unknown).flatMap((x) => x.idx)), has = (i) => r.rows[i].length || unk.has(i), some = s.lines.some((l, i) => has(i));
  const all = KO.all[id] != null ? KO.all[id] : made || !some, show = s.lines.map((l, i) => i).filter((i) => all || has(i));
  const sum = s.lines.reduce((a, l) => a + (l.qty || 0), 0);
  const res = bad.length ? ["bad", "고칠 곳이 있습니다. 보내기 전에 확인하세요."] : warn.length || noPrev ? ["warn", "틀린 곳은 없고, 눈으로 확인할 것이 있습니다."] : ["ok", "문제를 찾지 못했습니다."];
  return `<div class="koDoc" data-doc="${esc(id)}"><h3>${esc(s.name)}</h3>
    <p class="koP"><b>${s.lines.length}</b>줄 · 합계 <b>${sum.toLocaleString("en-US")}</b>${s.lines[0] ? ` · PO ${esc(s.lines[0].po)} · 납품요청일 ${esc(s.lines[0].due)}` : ""}</p>
    <p class="koRes ${res[0]}">${res[1]}</p>
    <ul class="koIss">${bad.concat(warn).map((x) => `<li class="${x.lv}">${esc(x.type)}: ${esc(x.title)}</li>`).join("")}${noPrev ? "<li>중복: 비교할 이전 차수 발주서가 없습니다. 1번에 넣으면 중복도 확인합니다.</li>" : ""}</ul>
    ${made ? `<div class="btns"><button class="pri" data-dl="${s.fac}">${s.fac}공장 발주서 받기 (.xls)</button><button data-dlx="${s.fac}">.xlsx로 받기 (테두리·색 포함)</button></div>` : ""}
    ${some ? `<label class="koP"><input type="checkbox" data-all="${esc(id)}"${all ? "" : " checked"}> 확인할 줄만 보기</label>` : ""}
    <div class="gwrap"><table class="grid"><thead><tr><th>순번</th><th>자재번호</th><th>수량</th><th>포장단위</th><th>납품요청일</th><th>확인할 내용</th></tr></thead><tbody>
    ${show.map((i) => { const l = s.lines[i], u = KO.units[KetOrder.key(l.name)];
      return `<tr class="${r.rows[i].some((x) => x.lv === "bad") ? "bad" : ""}"><td class="c">${esc(l.no)}</td><td>${esc(l.name)}</td><td class="n">${made ? `<input class="q" data-q="${s.fac}" data-n="${esc(l.name)}" value="${l.qty.toLocaleString("en-US")}" aria-label="${esc(l.name)} 수량">` : esc(isNaN(l.qty) ? l.qtyRaw : l.qty.toLocaleString("en-US"))}</td>
        <td class="n">${u ? u.toLocaleString("en-US") : l.name ? `<input class="u" data-u="${esc(l.name)}" placeholder="모름" inputmode="numeric" aria-label="${esc(l.name)} 포장단위">` : ""}</td><td class="c">${esc(l.due)}</td><td class="msg">${r.rows[i].map((x) => esc(x.text)).join("<br>")}</td></tr>`; }).join("")}
    </tbody></table></div></div>`;
}

function koInputs() { return { cha: +$("koCha").value || 0, recv: $("koRecv").value, due: $("koDue").value }; }
function koBuild(fac) { const t = koTemplate(fac); return KetOrder.build({ ...koInputs(), fac, items: KO.items[fac], codes: t.codes, notes: t.notes, pad: t.pad }); }
function koRenderMake() {
  const p = KO.pick;
  $("koMake").hidden = !p;
  if (!p) { $("koPick").innerHTML = `아직 넘어온 수주가 없습니다. <a href="balju.html${esc(location.search)}">발주 점검</a>에 ERP 수주현황까지 넣고, 수주 체크 표에서 <b>KET 발주서 만들기</b>를 누르세요.`; return; }
  const n = (f) => KO.items[f].length, bad = KO.items.bad;
  $("koPick").innerHTML = `${esc(koStamp(p.at))}에 체크한 수주 <b>${p.lines.length}</b>줄: 1공장(F5) <b>${n(1)}</b>품목, 2공장(F1·F2) <b>${n(2)}</b>품목`
    + (p.skip && p.skip.length ? `<br><b>KET로 발주하지 않는 품목이라 뺐습니다:</b> ${esc(uniq(p.skip.map((x) => `${x.name} (${x.vendor})`)).join(", "))}` : "")
    + (p.ask && p.ask.length ? `<br><b>KET 품목이 맞는지 확인하세요:</b> ${esc(uniq(p.ask).join(", "))}` : "")
    + (bad.length ? `<br><b>공장이나 수량을 몰라 넣지 못한 수주 ${bad.length}줄:</b> ${esc(bad.map((x) => `${x.name} ${x.so || ""}`).join(", "))}` : "");
  const o = koInputs(), facs = [1, 2].filter((f) => n(f)), noCode = facs.filter((f) => !koTemplate(f)), miss = [!o.cha && "차수", !o.recv && "접수일", !o.due && "납기일"].filter(Boolean);
  const wrong = o.recv && o.due && o.due <= o.recv ? "납기일이 접수일보다 뒤여야 합니다." : "";
  $("koNeed").innerHTML = [miss.length ? `<b>${miss.join(", ")}</b>을(를) 넣으면 발주서가 나옵니다.` : "", wrong, noCode.length ? `업체코드·인도처코드를 가져올 <b>${noCode.join("·")}공장 이전 발주서</b>를 1번에 넣어 주세요.` : ""].filter(Boolean).join("<br>");
  $("koDocs").innerHTML = miss.length || wrong ? "" : facs.filter((f) => koTemplate(f)).map((f) => koDocHtml(koBuild(f), true)).join("");
}
function koRenderChk() { $("koChkOut").innerHTML = KO.chk.map((s) => koDocHtml(s, false)).join(""); }
function koRender() { koRenderSrc(); koRenderMake(); koRenderChk(); }

function koDownload(fac, type) {
  const s = koBuild(fac); if (!s.lines.length) { toast("넣을 품목이 없습니다"); return; }
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, KetOrder.sheet(s), "Sheet1");
  const xls = type === "xls", u8 = XLSX.write(wb, { bookType: xls ? "biff8" : "xlsx", type: "array" });
  download(new Blob([u8], { type: xls ? "application/vnd.ms-excel" : "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }), safeName(`${s.name}.${type}`));
  koRemember([s]); koRenderSrc();
  toast(`${fac}공장 발주서 ${s.lines.length}줄을 받았습니다`);
}

function koDrop(zone, input, fn) {
  const z = $(zone), i = $(input), run = async (fs) => { if (fs.length) await fn(fs); };
  z.tabIndex = 0; z.addEventListener("click", () => i.click()); z.addEventListener("keydown", (e) => { if (e.key === "Enter") i.click(); });
  z.addEventListener("dragover", (e) => { e.preventDefault(); z.classList.add("over"); }); z.addEventListener("dragleave", () => z.classList.remove("over"));
  z.addEventListener("drop", (e) => { e.preventDefault(); z.classList.remove("over"); run([...e.dataTransfer.files]); });
  i.addEventListener("change", () => { const fs = [...i.files]; i.value = ""; run(fs); });
}
function koLoadPick() {
  KO.pick = store.get(LS_KO_PICK, null);
  if (KO.pick) KO.items = KetOrder.group(KO.pick.lines);
}
function initKetOrder() {
  KO.prev = store.get(LS_KO_PREV, []); KO.units = store.get(LS_KO_UNIT, {}); koLoadPick();
  $("koRecv").value = fmtDate(new Date());
  koDrop("koPrevDrop", "koPrev", async (fs) => {
    const got = await koReadOrders(fs), bad = got.filter((s) => s.err); koRemember(got.filter((s) => !s.err)); koRender();
    toast(bad.length ? `${bad.map((s) => s.name).join(", ")}: ${bad[0].err}` : `이전 발주서 ${got.length}개를 넣었습니다`);
  });
  koDrop("koUnitDrop", "koUnit", async (fs) => {
    let n = 0; const bad = [];
    for (const f of fs) { try { const wb = await koRead(f); let u = null; for (const sn of wb.SheetNames) { u = KetOrder.parseUnits(sheetRows(wb, sn)); if (u) break; } if (u) { Object.assign(KO.units, u); n += Object.keys(u).length; } else bad.push(f.name); } catch (e) { console.error(e); bad.push(f.name); } }
    koSave(LS_KO_UNIT, KO.units); koRender();
    toast(bad.length ? `${bad.join(", ")}: 품목명 · 포장단위수량 열을 찾지 못했습니다` : `${n}품목의 포장단위를 읽었습니다`);
  });
  koDrop("koChkDrop", "koChk", async (fs) => { KO.chk = await koReadOrders(fs); koRemember(KO.chk.filter((s) => !s.err)); koRender(); });
  for (const id of ["koCha", "koRecv", "koDue"]) $(id).addEventListener("change", koRenderMake);
  document.addEventListener("click", (e) => {
    const d = e.target.dataset || {};
    if (d.del != null) { KO.prev = KO.prev.filter((p) => p.id !== d.del); koSave(LS_KO_PREV, KO.prev); koRender(); }
    else if (e.target.id === "koUnitDel") { KO.units = {}; koSave(LS_KO_UNIT, KO.units); koRender(); }
    else if (d.dl) koDownload(+d.dl, "xls"); else if (d.dlx) koDownload(+d.dlx, "xlsx");
  });
  document.addEventListener("change", (e) => {
    const t = e.target, d = t.dataset || {}, y = window.scrollY;
    if (d.all != null) KO.all[d.all] = !t.checked;
    else if (d.u != null) { const v = toNum(t.value); if (!(v > 0)) return; KO.units[KetOrder.key(d.u)] = v; koSave(LS_KO_UNIT, KO.units); }
    else if (d.q) { const it = KO.items[d.q].find((x) => x.name === d.n); if (it) it.qty = Math.max(0, toNum(t.value)); }
    else return;
    koRender(); window.scrollTo(0, y);
  });
  // 발주 점검 화면에서 다시 넘기면 열려 있는 이 화면도 바로 바뀐다
  window.addEventListener("storage", (e) => { if (e.key === LS_KO_PICK) { koLoadPick(); koRender(); } });
  koRender();
}
