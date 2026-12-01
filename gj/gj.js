/* 계장님 전용 화면(gj/) 공통: 위쪽 메뉴, 날짜·주차, 복사, 저장, 설정 파일 읽기 */
"use strict";
const GJ_PAGES = [
  ["index.html", "🏠 홈"], ["today.html", "✅ 오늘 할 일"], ["mails.html", "✉ 메일 문안"], ["vendors.html", "🏢 업체 카드"],
  ["calendar.html", "📅 달력"], ["closing.html", "📋 월말 마감"], ["calc.html", "🧮 계산기"], ["words.html", "📖 용어"],
  ["help.html", "🆘 막힐 때"], ["print.html", "🖨 한 장 요약"],
];
const TOOL = (p) => "../" + p;   // 실제 메일·엑셀을 만드는 화면(한 단계 위 폴더)
const $g = (id) => document.getElementById(id);
const escG = (s) => String(s ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
const p2 = (n) => String(n).padStart(2, "0");
const KO_DAY = "일월화수목금토";
const ymdG = (d) => `${d.getFullYear()}-${p2(d.getMonth() + 1)}-${p2(d.getDate())}`;
const mondayG = (d = new Date()) => { const x = new Date(d); x.setHours(0, 0, 0, 0); x.setDate(x.getDate() - ((x.getDay() + 6) % 7)); return x; };
const addD = (d, n) => { const x = new Date(d); x.setDate(x.getDate() + n); return x; };
const koMD = (d) => `${d.getMonth() + 1}/${d.getDate()}(${KO_DAY[d.getDay()]})`;
const koFull = (d) => `${d.getMonth() + 1}월 ${d.getDate()}일(${KO_DAY[d.getDay()]})`;
/* 주차: 메일 작성기와 같은 규칙(그 주 목요일이 속한 달, 목요일 날짜 ÷ 7 올림) */
const weekOf = (d) => { const thu = addD(mondayG(d), 3); return [thu.getMonth() + 1, Math.ceil(thu.getDate() / 7)]; };
const weekText = (d) => { const [m, w] = weekOf(d); return `${m}월 ${w}주`; };
const lsG = {
  get(k, d) { try { const v = localStorage.getItem(k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} },
};
let gjToastT = null;
function gjToast(m) { let t = $g("gjToast"); if (!t) { t = document.createElement("div"); t.id = "gjToast"; t.className = "toast"; document.body.appendChild(t); } t.textContent = m; t.classList.add("show"); clearTimeout(gjToastT); gjToastT = setTimeout(() => t.classList.remove("show"), 2200); }
async function gjCopy(text, msg = "복사했습니다") {
  try { await navigator.clipboard.writeText(text); gjToast(msg); }
  catch (e) { const ta = document.createElement("textarea"); ta.value = text; document.body.appendChild(ta); ta.select(); try { document.execCommand("copy"); gjToast(msg); } catch (e2) { gjToast("복사하지 못했습니다. 직접 선택해 복사하세요"); } ta.remove(); }
}
/* 위쪽 머리 + 메뉴 */
function gjHeader(title, sub) {
  const here = location.pathname.split("/").pop() || "index.html";
  const top = document.createElement("div"); top.className = "top";
  top.innerHTML = `<div class="in"><h1>${escG(title)}</h1><span class="sub">${escG(sub || "")}</span><span class="sp"></span><a class="home" href="index.html">계장님 홈</a></div>`;
  const nav = document.createElement("nav"); nav.className = "gn";
  nav.innerHTML = `<div class="in">${GJ_PAGES.map(([h, t]) => `<a href="${h}" class="${h === here ? "on" : ""}">${t}</a>`).join("")}</div>`;
  document.body.prepend(nav); document.body.prepend(top);
  const f = document.createElement("footer"); f.className = "gf";
  f.innerHTML = "이 화면은 이 PC의 브라우저 안에서만 동작합니다. 체크·메모는 이 PC에 저장됩니다. 고칠 점은 화면을 캡처해서 남효주에게 알려 주세요.";
  document.body.appendChild(f);
}
/* 설정 파일(config_kim.xlsx)의 업체 목록 — 계장님 담당(내업체제외에 없는 활성 업체) */
async function gjVendors() {
  const wb = XLSX.read(await (await fetch(TOOL("config_kim.xlsx") + "?t=" + Date.now(), { cache: "no-store" })).arrayBuffer(), { type: "array" });
  const set = {}; XLSX.utils.sheet_to_json(wb.Sheets["설정"], { header: 1 }).forEach((r) => { if (r[0]) set[String(r[0]).trim()] = r[1]; });
  const no = (v) => /^(N|NO|X|0)$/i.test(String(v ?? "").trim());
  const exc = String(set["내업체제외"] || "").split(/[,;\n]/).map((x) => x.trim()).filter(Boolean);
  const all = XLSX.utils.sheet_to_json(wb.Sheets["업체"], { defval: "" }).filter((r) => String(r["업체"]).trim() && !String(r["업체"]).startsWith("※") && !no(r["활성"]));
  const mine = all.filter((r) => !exc.includes(String(r["업체"]).trim()));
  return { set, all, mine, exc, no };
}
