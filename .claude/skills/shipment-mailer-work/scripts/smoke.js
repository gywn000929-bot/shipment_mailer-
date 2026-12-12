// 모든 화면을 띄워 자바스크립트 오류가 없는지, 계장님 메뉴 필수 항목이 보이는지 확인한다.
// 실행: 저장소 루트에서  LC_ALL=C.UTF-8 node .claude/skills/shipment-mailer-work/scripts/smoke.js
// 결과: 화면마다 PASS / FAIL / SKIP, 하나라도 FAIL이면 종료 코드 1.
const { chromium } = require('playwright');
const { spawn } = require('child_process');
const fs = require('fs');
const path = require('path');

const ROOT = process.cwd();
const PORT = 8000 + Math.floor(Math.random() * 900);
const BASE = `http://127.0.0.1:${PORT}/`;

// 계장님 기본 링크(index.html) ☰ 더보기에 꼭 있어야 하는 항목
const KIM_MENU = [
  ['index.html', '메일 작성기'],
  ['list.html', '주간 리스트'],
  ['inbound.html', '입고 파일'],
  ['balju.html', '발주 점검'],
];

function pages() {
  const top = fs.readdirSync(ROOT).filter((f) => f.endsWith('.html'));
  const gj = fs.existsSync(path.join(ROOT, 'gj'))
    ? fs.readdirSync(path.join(ROOT, 'gj')).filter((f) => f.endsWith('.html')).map((f) => 'gj/' + f)
    : [];
  return [...top, ...gj]; // v1206/ 고정 사본은 검사하지 않는다
}

async function waitForServer() {
  for (let i = 0; i < 50; i++) {
    try { const r = await fetch(BASE); if (r.ok) return; } catch (e) {}
    await new Promise((r) => setTimeout(r, 100));
  }
  throw new Error('로컬 서버가 뜨지 않았습니다');
}

(async () => {
  if (!fs.existsSync(path.join(ROOT, 'index.html'))) {
    console.error('저장소 루트(index.html이 있는 폴더)에서 실행하세요.');
    process.exit(2);
  }
  const server = spawn('python3', ['-m', 'http.server', String(PORT), '--bind', '127.0.0.1'], { cwd: ROOT, stdio: 'ignore' });
  let failed = 0;
  try {
    await waitForServer();
    const browser = await chromium.launch();
    const ctx = await browser.newContext();

    for (const p of pages()) {
      const page = await ctx.newPage();
      const errors = [];
      const cdnFailed = [];
      page.on('pageerror', (e) => errors.push(e.message));
      page.on('requestfailed', (r) => { if (!r.url().startsWith(BASE)) cdnFailed.push(r.url()); });
      let status = 'PASS', note = '';
      try {
        await page.goto(BASE + p, { waitUntil: 'load', timeout: 20000 });
        await page.waitForTimeout(500);
      } catch (e) {
        errors.push('열기 실패: ' + e.message.split('\n')[0]);
      }
      if (errors.length && cdnFailed.length) {
        status = 'SKIP'; note = `외부 라이브러리를 받지 못함 (${cdnFailed.length}개) → 오류 판단 불가`;
      } else if (errors.length) {
        status = 'FAIL'; note = errors.slice(0, 3).join(' | '); failed++;
      }
      console.log(`${status.padEnd(4)}  ${p}${note ? '  — ' + note : ''}`);
      await page.close();
    }

    // 계장님 메뉴: 기본 링크(내 링크 표시 없음)에서 필수 항목이 보이는지
    const page = await ctx.newPage();
    await page.goto(BASE + 'index.html?me=0', { waitUntil: 'load' });
    await page.evaluate(() => document.querySelectorAll('details.menu').forEach((d) => (d.open = true)));
    for (const [href, label] of KIM_MENU) {
      const visible = await page.evaluate((h) => {
        const a = [...document.querySelectorAll('.menuBox a')].find((x) => x.getAttribute('href') === h);
        return !!a && getComputedStyle(a).display !== 'none';
      }, href);
      if (!visible) failed++;
      console.log(`${visible ? 'PASS' : 'FAIL'}  계장님 메뉴: ${label}`);
    }
    await browser.close();
  } finally {
    server.kill();
  }
  console.log(failed ? `\nFAIL ${failed}건` : '\n모두 통과');
  process.exit(failed ? 1 : 0);
})();
