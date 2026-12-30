/* 필증 요청 메일 초안 (week.html): 필증이 아직 없는 인보이스 번호로 관세사에게 보낼 메일을 만든다.
   보내지 않는다. Outlook 임시 보관함 초안(이 PC 메일 작성기 프로그램)이나 .eml 파일까지만.
   받는 사람 · 문구는 이 PC 브라우저에만 기억한다(저장소가 공개라 주소를 코드에 적지 않는다). whPermit(week-hub.js)이 부른다. */
"use strict";
const PM_LS = "week_permit_mail_v1", PM_LIST = "{인보이스}";
const PM_BODY = `안녕하세요.\n\n아래 인보이스 건의 수출신고필증이 아직 확인되지 않아 연락드립니다.\n발급되었으면 PDF로 보내 주시기 바랍니다.\n\n${PM_LIST}\n\n감사합니다.`;
const PM = { list: "" };
const pmOpt = () => Object.assign({ to: "", cc: "", subject: "수출신고필증 요청의 건", body: PM_BODY }, store.get(PM_LS, {}));
const pmSave = (o) => store.set(PM_LS, Object.assign(store.get(PM_LS, {}), o));
/** nos: 필증 없는 인보이스 번호, unread: 번호를 못 읽은 필증 수 */
function pmShow(nos, unread) {
  const box = $("pmBox"); if (!box || wkIsKim()) return;
  box.hidden = !nos.length; const list = nos.map((n) => "- " + n).join("\n");
  $("pmWarn").textContent = unread ? `번호를 못 읽은 필증이 ${unread}개 있습니다. 이미 받은 건인지 먼저 확인하세요.` : "";
  $("pmTitle").textContent = `📧 필증 요청 메일 초안 만들기 (${nos.length}건)`;
  if (list === PM.list) return;   // 같은 목록이면 고치던 글을 덮지 않는다
  PM.list = list; const o = pmOpt();
  $("pmTo").value = o.to; $("pmCc").value = o.cc; $("pmSubject").value = o.subject; $("pmBody").value = o.body.replace(PM_LIST, () => list);
}
function pmMail(needTo) {
  const to = parseEmails($("pmTo").value), cc = parseEmails($("pmCc").value), subject = $("pmSubject").value.replace(/\s+/g, " ").trim() || "수출신고필증 요청의 건", body = $("pmBody").value;
  const bad = [$("pmTo"), $("pmCc")].find((i) => i.value.split(/[,;\s]+/).filter(Boolean).length !== parseEmails(i.value).length);
  if (bad || (needTo && !to.length)) { toast(bad ? "메일 주소 모양이 맞는지 확인해 주세요." : "받는 사람에 관세사 메일 주소를 적어 주세요."); (bad || $("pmTo")).focus(); return null; }
  return { to, cc, subject, body };
}
const pmHtml = (t) => `<div style="font-family:'맑은 고딕';font-size:9pt">${esc(t).replace(/\r?\n/g, "<br>")}</div>`;
function pmEml() {
  const m = pmMail(true); if (!m) return;
  const b = (s) => { let x = ""; for (const c of new TextEncoder().encode(s)) x += String.fromCharCode(c); return btoa(x); };
  const L = ["X-Unsent: 1", "MIME-Version: 1.0", "To: " + m.to.join(", "), ...(m.cc.length ? ["Cc: " + m.cc.join(", ")] : []), `Subject: =?UTF-8?B?${b(m.subject)}?=`,
    'Content-Type: text/html; charset="utf-8"', "Content-Transfer-Encoding: base64", "", b(`<html><body>${pmHtml(m.body)}</body></html>`).replace(/.{76}/g, "$&\r\n"), ""];
  download(new Blob([L.join("\r\n")], { type: "message/rfc822" }), safeName(m.subject) + ".eml");
  toast("메일 파일을 받았습니다. 더블클릭해 내용과 서명을 확인하고 보내세요.");
}
async function pmOutlook() {
  const m = pmMail(true); if (!m) return;
  const btn = $("btnPmOutlook"); btn.disabled = true;
  try {
    await ibApi("/api/outlook_drafts", { mails: [{ to: m.to, cc: m.cc, subject: m.subject, html: pmHtml(m.body), html_has_sig: false, sig_text: "", attachments: [] }] });
    toast("✅ Outlook 임시 보관함에 초안을 넣었습니다. 확인하고 보내세요.");
  } catch (e) { alert("초안을 넣지 못했습니다: " + (e.message || e) + "\n\n급하면 「메일 파일 받기」를 쓰세요."); }
  finally { btn.disabled = false; }
}
document.addEventListener("DOMContentLoaded", () => {
  if (!$("pmBox")) return;
  for (const [id, k] of [["pmTo", "to"], ["pmCc", "cc"], ["pmSubject", "subject"]]) $(id).addEventListener("input", () => pmSave({ [k]: $(id).value }));
  $("pmBody").addEventListener("input", () => { const v = $("pmBody").value; if (PM.list && v.includes(PM.list)) pmSave({ body: v.replace(PM.list, () => PM_LIST) }); });   // 번호를 뺀 글은 이번 한 번만
  $("btnPmOutlook").onclick = pmOutlook; $("btnPmEml").onclick = pmEml;
  $("btnPmReset").onclick = () => { pmSave({ body: PM_BODY, subject: "수출신고필증 요청의 건" }); $("pmSubject").value = pmOpt().subject; $("pmBody").value = PM_BODY.replace(PM_LIST, () => PM.list); };
});
