/* 메일 문구 보관함 (mailbox.html)
   자주 쓰는 메일 양식을 고르고 엑셀 표를 붙여 넣으면 본문이 완성된다. 메일은 보내지 않고 복사·새 메일 창까지만.
   양식은 이 PC(브라우저)에 저장. 처음 양식은 아래 MB_SEED. */
"use strict";
const MB_LS = "mailbox_tpl_v1";
const MB_WHO = new URLSearchParams(location.search).get("who") === "kim" ? "kim" : "nam";
const MB_ME = MB_WHO === "kim"
  ? { ko: "안녕하세요. 대아홀딩스 김민지 계장입니다.", en: "Best Regards,\nMinji." }
  : { ko: "안녕하세요. 대아홀딩스 남효주 입니다.", en: "Best Regards,\nHyoju." };
const MB_SEED = [
  { name: "P/O 요청 (태국 법인)", subj: "[{공장}] Insufficient balance - PO request", body: "Dear {받는분},\n\nPlease see an insufficient balance of {공장}.\nAfter checking below, send us PO ASAP.\n{메모}\n{표}\n\nThanks.\n{서명}" },
  { name: "수량 차이 확인 (태국 법인)", subj: "[{공장}] Quantity difference - invoice vs receipt", body: "Dear {받는분},\n\nPlease see the quantity difference between the invoice and the actual receipt below.\nPlease check and let us know.\n{메모}\n{표}\n\nThanks.\n{서명}" },
  { name: "입고 일정 확인 (국내 업체)", subj: "입고 일정 확인 요청의 건 ({오늘})", body: "{인사}\n수고 많으십니다.\n\n하기 품목 입고 일정 회신 부탁드립니다.\n{메모}\n{표}\n\n감사합니다." },
  { name: "미입고 확인 (국내 업체)", subj: "미입고 품목 확인 요청의 건 ({오늘})", body: "{인사}\n수고 많으십니다.\n\n하기 품목이 아직 입고되지 않아 확인 부탁드립니다.\n출하 예정일 회신 부탁드립니다.\n{메모}\n{표}\n\n감사합니다." },
  { name: "수량 차이 확인 (국내 업체)", subj: "입고 수량 차이 확인 요청의 건 ({오늘})", body: "{인사}\n수고 많으십니다.\n\n하기 품목의 명세서 수량과 실제 입고 수량이 달라 확인 부탁드립니다.\n{메모}\n{표}\n\n감사합니다." },
  { name: "내부 보고", subj: "{메모}", body: "수고 많으십니다.\n하기 내용 보고드립니다.\n\n{표}\n\n감사합니다." },
];
let MB = store.get(MB_LS, null) || { list: MB_SEED.map((x) => ({ ...x })), cur: 0 };
const mbSave = () => store.set(MB_LS, MB);
const mbToday = () => { const d = new Date(); return `${d.getMonth() + 1}/${d.getDate()}`; };

function mbRows() {   // 붙여넣은 표(탭 구분) → 2차원 배열. 빈 줄 제외
  return $("mbTable").value.split(/\r?\n/).filter((l) => l.trim()).map((l) => l.split("\t").map((c) => c.trim()));
}
function mbTableHtml(rows) {
  if (!rows.length) return "";
  const w = Math.max(...rows.map((r) => r.length));
  const cell = (c, tag) => `<${tag} style="border:1px solid #808080;padding:3px 8px;${tag === "th" ? "background:#2E5C8A;color:#fff;" : ""}${/^-?[\d,.]+$/.test(c) ? "text-align:right;" : ""}white-space:nowrap">${esc(c)}</${tag}>`;
  return `<table style="border-collapse:collapse;font-family:'맑은 고딕',Calibri,sans-serif;font-size:10pt">`
    + rows.map((r, i) => `<tr>${Array.from({ length: w }, (_, k) => cell(r[k] || "", i ? "td" : "th")).join("")}</tr>`).join("") + "</table>";
}
function mbFill(t, forHtml) {
  const rows = mbRows(), map = {
    "{받는분}": clean($("mbTo").value) || "", "{공장}": clean($("mbFac").value) || "", "{메모}": clean($("mbNote").value),
    "{인사}": MB_ME.ko, "{서명}": MB_ME.en, "{오늘}": mbToday(),
  };
  let s = t;
  for (const [k, v] of Object.entries(map)) s = s.split(k).join(forHtml ? esc(v) : v);
  if (forHtml) s = s.replace(/\n/g, "<br>");
  const tbl = forHtml ? mbTableHtml(rows) : rows.map((r) => r.join("\t")).join("\n");
  s = s.split("{표}").join(tbl);
  return s.replace(forHtml ? /(<br>){3,}/g : /\n{3,}/g, forHtml ? "<br><br>" : "\n\n");
}
function mbRender() {
  const t = MB.list[MB.cur] || MB.list[0];
  $("mbList").innerHTML = MB.list.map((x, i) => `<button type="button" data-i="${i}" class="${i === MB.cur ? "on" : ""}">${esc(x.name)}</button>`).join("");
  if (!t) { $("mbPrev").textContent = "양식이 없습니다. 아래에서 새 양식을 만드세요."; return; }
  $("mbSubj").value = mbFill(t.subj, false);
  $("mbPrev").innerHTML = mbFill(t.body, true);
  const n = mbRows().length; $("mbInfo").textContent = n ? `표 ${Math.max(0, n - 1)}줄` : "";
  const plain = mbFill(t.body, false);
  $("mbMailto").href = `mailto:?subject=${encodeURIComponent($("mbSubj").value)}&body=${encodeURIComponent(plain)}`;
}
function mbEditor() {
  const t = MB.list[MB.cur] || { name: "", subj: "", body: "" };
  $("mbName").value = t.name; $("mbSubjT").value = t.subj; $("mbTpl").value = t.body;
}
async function mbCopy() {
  const t = MB.list[MB.cur]; if (!t) return;
  const html = `<div style="font-family:'맑은 고딕',Calibri,sans-serif;font-size:10pt">${mbFill(t.body, true)}</div>`, plain = mbFill(t.body, false);
  try {
    if (window.ClipboardItem) await navigator.clipboard.write([new ClipboardItem({ "text/html": new Blob([html], { type: "text/html" }), "text/plain": new Blob([plain], { type: "text/plain" }) })]);
    else await navigator.clipboard.writeText(plain);
    toast("본문을 복사했습니다. Outlook 새 메일에 붙여넣으세요");
  } catch { toast("복사가 막혀 있습니다. 미리보기를 직접 골라 복사하세요"); }
}
function initMailbox() {
  $("mbList").addEventListener("click", (e) => { const b = e.target.closest("button[data-i]"); if (!b) return; MB.cur = +b.dataset.i; mbSave(); mbEditor(); mbRender(); });
  ["mbTo", "mbFac", "mbNote", "mbTable"].forEach((id) => $(id).addEventListener("input", mbRender));
  $("btnMbCopy").onclick = mbCopy;
  $("btnMbSubj").onclick = async () => { try { await navigator.clipboard.writeText($("mbSubj").value); toast("제목을 복사했습니다"); } catch { toast("복사하지 못했습니다"); } };
  $("btnTplSave").onclick = () => {
    const x = { name: clean($("mbName").value) || "새 양식", subj: $("mbSubjT").value, body: $("mbTpl").value };
    if (MB.list[MB.cur]) MB.list[MB.cur] = x; else { MB.list.push(x); MB.cur = MB.list.length - 1; }
    mbSave(); mbRender(); toast("양식을 저장했습니다");
  };
  $("btnTplNew").onclick = () => { MB.list.push({ name: "새 양식", subj: "", body: "{인사}\n수고 많으십니다.\n\n{표}\n\n감사합니다." }); MB.cur = MB.list.length - 1; mbSave(); mbEditor(); mbRender(); };
  $("btnTplDel").onclick = () => { if (!MB.list[MB.cur] || !confirm(`"${MB.list[MB.cur].name}" 양식을 지울까요?`)) return; MB.list.splice(MB.cur, 1); MB.cur = 0; mbSave(); mbEditor(); mbRender(); };
  $("btnTplReset").onclick = () => { if (!confirm("처음 양식으로 되돌릴까요? 고친 양식과 새로 만든 양식은 사라집니다.")) return; MB = { list: MB_SEED.map((x) => ({ ...x })), cur: 0 }; mbSave(); mbEditor(); mbRender(); };
  mbEditor(); mbRender();
}
