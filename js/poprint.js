/* 주문서 PDF 한번에 인쇄: ZIP(또는 PDF 여러 개)에서 PDF만 골라 파일 이름 순서로 하나로 합쳐 인쇄 창을 띄운다.
   check.html의 파일 넣기 칸을 같이 쓴다(ckAddFiles가 부름). 모든 처리는 브라우저 안에서만 한다. */
"use strict";

const pp = { files: [], url: "", key: "", busy: false }; // files: [{name, bytes, pages}]
const pp$ = (id) => document.getElementById(id);
const ppEsc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
const ppBase = (n) => String(n).split(/[\\/]/).pop();
const ppSort = (a, b) => a.name.localeCompare(b.name, "ko", { numeric: true });

/** ZIP 안의 한글 파일 이름: UTF-8이 아니면 윈도우 한글(CP949)로 읽는다 */
function ppZipName(bytes) {
  const u = bytes instanceof Uint8Array ? bytes : Uint8Array.from(bytes, (c) => (typeof c === "string" ? c.charCodeAt(0) : c));
  try { return new TextDecoder("utf-8", { fatal: true }).decode(u); } catch (e) { return new TextDecoder("euc-kr").decode(u); }
}
/** 넣은 파일 중 ZIP은 풀어서 안의 엑셀·PDF로 바꾼다. {files, bad} */
async function ppExpand(list) {
  const files = [], bad = [];
  for (const f of list) {
    if (!/\.zip$/i.test(f.name)) { files.push(f); continue; }
    if (typeof JSZip === "undefined") { bad.push(`${f.name}: ZIP을 푸는 기능을 못 불러왔습니다 (인터넷 연결 확인 후 Ctrl+F5)`); continue; }
    try {
      const z = await JSZip.loadAsync(await f.arrayBuffer(), { decodeFileName: ppZipName });
      const inside = Object.values(z.files).filter((e) => !e.dir && !/(^|\/)(__MACOSX\/|\.|~\$)/.test(e.name) && /\.(pdf|xlsx?)$/i.test(e.name));
      if (!inside.length) bad.push(`${f.name}: 안에 PDF나 엑셀이 없음`);
      for (const e of inside) {
        try { files.push(new File([await e.async("uint8array")], ppBase(e.name))); }
        catch (err) { bad.push(`${ppBase(e.name)}: ZIP에서 꺼내지 못함 (암호가 걸렸거나 깨진 파일)`); }
      }
    } catch (e) { bad.push(`${f.name}: ZIP을 열 수 없음 (암호가 걸렸거나 깨진 파일)`); }
  }
  return { files, bad };
}
/** PDF 하나를 목록에 더한다. 같은 이름은 새로 넣은 것으로 바꾼다. 못 읽으면 이유를 돌려준다. */
async function ppAddPdf(file) {
  if (typeof PDFLib === "undefined") return `${file.name}: PDF 기능을 못 불러왔습니다 (인터넷 연결 확인 후 Ctrl+F5)`;
  const bytes = new Uint8Array(await file.arrayBuffer());
  let pages;
  try { pages = (await PDFLib.PDFDocument.load(bytes)).getPageCount(); }
  catch (e) { return `${file.name}: PDF를 읽을 수 없어 인쇄에서 뺐습니다 (암호가 걸렸거나 깨진 파일)`; }
  pp.files = pp.files.filter((x) => x.name !== file.name).concat({ name: file.name, bytes, pages }).sort(ppSort);
  ppReset();
  return "";
}
function ppReset() { if (pp.url) URL.revokeObjectURL(pp.url); pp.url = ""; pp.key = ""; }
function ppClear() { pp.files = []; ppReset(); const fr = pp$("ppFrame"); if (fr) fr.remove(); ppRender(); }

/** 합친 PDF 주소. duplex면 장수가 홀수인 PO 뒤에 빈 쪽을 넣어, 양면으로 뽑아도 PO마다 새 종이에서 시작한다. */
async function ppMerged() {
  const duplex = pp$("ppDuplex").checked, key = String(duplex);
  if (pp.url && pp.key === key) return pp.url;
  const { PDFDocument } = PDFLib, out = await PDFDocument.create();
  for (let i = 0; i < pp.files.length; i++) {
    const src = await PDFDocument.load(pp.files[i].bytes);
    const pages = await out.copyPages(src, src.getPageIndices());
    pages.forEach((p) => out.addPage(p));
    if (duplex && pages.length % 2 && i < pp.files.length - 1) { const s = pages[pages.length - 1].getSize(); out.addPage([s.width, s.height]); }
  }
  const bytes = await out.save();
  ppReset();
  pp.url = URL.createObjectURL(new Blob([bytes], { type: "application/pdf" })); pp.key = key;
  return pp.url;
}
async function ppRun(work) {
  if (pp.busy || !pp.files.length) return;
  pp.busy = true; ["ppPrint", "ppSave"].forEach((id) => { pp$(id).disabled = true; });
  pp$("ppMsg").textContent = "PDF를 합치는 중...";
  try { pp$("ppMsg").textContent = await work(await ppMerged()); }
  catch (e) { console.warn(e); pp$("ppMsg").textContent = "⚠ PDF를 합치지 못했습니다. 「비우기」 후 다시 넣어 보세요."; }
  pp.busy = false; ["ppPrint", "ppSave"].forEach((id) => { pp$(id).disabled = false; });
}
function ppPrint() {
  if (navigator.pdfViewerEnabled === false) return ppSave(); // 브라우저가 PDF를 바로 못 여는 설정이면 받아서 인쇄
  return ppRun((url) => new Promise((done) => {
    const old = pp$("ppFrame"); if (old) old.remove();
    const fr = document.createElement("iframe");
    fr.id = "ppFrame"; fr.title = "인쇄할 주문서"; fr.style.cssText = "position:fixed;right:0;bottom:0;width:1px;height:1px;border:0;opacity:0";
    setTimeout(() => done("⚠ 인쇄 창을 띄우지 못했습니다. 「PDF 하나로 받기」로 받아 열고 Ctrl+P를 누르세요."), 15000); // 이미 떴으면 아무 일 없음
    fr.onload = () => setTimeout(() => {
      try { fr.contentWindow.focus(); fr.contentWindow.print(); done("인쇄 창이 안 뜨면 「PDF 하나로 받기」로 받아 열고 Ctrl+P를 누르세요."); }
      catch (e) { done("⚠ 인쇄 창을 띄우지 못했습니다. 「PDF 하나로 받기」로 받아 열고 Ctrl+P를 누르세요."); }
    }, 300);
    fr.src = url; document.body.appendChild(fr);
  }));
}
function ppSaveName() {
  const n = pp.files.map((f) => f.name.replace(/\.pdf$/i, ""));
  return n.length === 1 ? `${n[0]}.pdf` : `${n[0]} 외 ${n.length - 1}건 인쇄용.pdf`;
}
function ppSave() {
  return ppRun((url) => {
    const a = document.createElement("a"); a.href = url; a.download = ppSaveName(); document.body.appendChild(a); a.click(); a.remove();
    return "받았습니다. 받은 파일을 열고 Ctrl+P 한 번이면 됩니다.";
  });
}
function ppRender() {
  const box = pp$("ppCard"); if (!box) return;
  box.style.display = pp.files.length ? "" : "none";
  if (!pp.files.length) return;
  pp$("ppSum").textContent = `PDF ${pp.files.length}개 · 모두 ${pp.files.reduce((a, f) => a + f.pages, 0)}쪽 · 파일 이름 순서`;
  pp$("ppList").innerHTML = pp.files.map((f) => `<tr><td>${ppEsc(f.name)}</td><td class="nw">${f.pages}쪽</td></tr>`).join("");
  pp$("ppMsg").textContent = "";
}
function initPoPrint() {
  pp$("ppPrint").addEventListener("click", ppPrint);
  pp$("ppSave").addEventListener("click", ppSave);
  pp$("btnClear").addEventListener("click", ppClear);
}
