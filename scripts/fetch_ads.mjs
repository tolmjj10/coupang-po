/**
 * 쿠팡 광고센터 > 광고보고서 > 광고 보고서 > 매출 성장 광고 보고서 자동 생성·다운로드
 *   기간 설정(params) · 일별 · 캠페인 전체 선택
 *   ① 캠페인>광고그룹>상품          : 합계용 (노출·클릭·광고비 전부 포함)
 *   ② 캠페인>광고그룹>상품>키워드   : 키워드 분석용 (클릭 없는 키워드 포함 — 하루 60MB라 하루씩 받는다)
 * 설정: settlement_files/ads/params.json {from,to,dest,reports:[...]}  ← scripts/refresh_ads.py 가 만든다
 * 결과: settlement_files/ads/result.json {files:{vendorItem:[경로],keyword:[경로]}}
 * 보고서 목록은 계정 공용이라, 방금 만든 보고서 ID 로만 완료 확인·다운로드한다.
 */
import fs from "node:fs/promises";
import { execFileSync } from "node:child_process";

const DIR = "C:/Users/admin/Desktop/17. claude/po/settlement_files/ads";
const URL_PA = "https://advertising.coupang.com/marketing-reporting/billboard/reports/pa";
const URL_DASH = "https://advertising.coupang.com/marketing/dashboard/sales?_cap_client=SUPPLIERHUB";
const NAME = "쿠팡 광고보고서 자동";
const LABEL = { vendorItem: "캠페인 > 광고그룹 > 상품", keyword: "캠페인 > 광고그룹 > 상품 > 키워드" };
const P = JSON.parse(await fs.readFile(`${DIR}/params.json`, "utf-8"));

const entry = (await listTaskSpaces()).find(s => s.name === NAME);
const task = !entry ? await createTaskSpace(NAME)
  : entry.ownership === "user" ? await claimTaskSpace(NAME)
  : entry.ownership === "agentDelegatedToUser" ? await takeOverTaskSpace(NAME)
  : await useTaskSpace(NAME);
const page = await task.newPage();

const wait = ms => page.waitForTimeout(ms);
const must = (ok, msg) => { if (!ok) throw new Error(msg); };
const isLogin = u => /login/i.test(u);

async function supplierLogin() {   // download_coupang.mjs 와 같은 저장 자격증명
  const out = execFileSync("powershell.exe", ["-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
    "C:/Users/admin/Desktop/17. claude/po/daily-sales/read_credential.ps1", "-Target", "coupang-supplier"], { encoding: "utf-8" });
  const { user, pass } = JSON.parse(out.trim());
  const idSel = 'input[name="username"], input[name="loginId"], input[type="text"]';
  await page.waitForSelector(idSel, { timeout: 15000 });
  await page.fill(idSel, user);
  await page.fill('input[type="password"]', pass);
  await page.evaluate(() => {
    const b = document.querySelector('button[type="submit"], input[type="submit"]')
      || [...document.querySelectorAll("button")].find(x => x.textContent.trim() === "로그인");
    b.click();
  });
  await wait(6000);
}

async function openReport() {
  await page.goto(URL_PA, { timeout: 60000 });
  await wait(2500);
  if (isLogin(await page.url())) {
    console.log("[login] 광고센터 로그인 화면 → 로켓배송 판매자 · 한국 선택");
    await page.goto(URL_DASH, { timeout: 60000 });
    await wait(2500);
    if (/advertising\.coupang\.com\/user\/login/.test(await page.url())) {
      await page.click('role:button[name="로그인하기"]');
      await wait(1500);
      await page.evaluate(() => {
        const l = [...document.querySelectorAll("[role=dialog] label, .ant-modal label")].find(e => e.textContent.includes("한국"));
        if (l) l.click();
      });
      await wait(500);
      await page.evaluate(() => {
        const b = [...document.querySelectorAll("button")].find(x => x.textContent.trim() === "광고센터로 가기");
        if (b) b.click();
      });
      await wait(7000);
    }
    if (isLogin(await page.url())) await supplierLogin();
    must(!isLogin(await page.url()), "LOGIN_FAILED: 광고센터 로그인 안 됨");
    await page.goto(URL_PA, { timeout: 60000 });
    await wait(2500);
  }
  await page.waitForFunction(() => [...document.querySelectorAll("button")].some(b => b.textContent.trim() === "보고서 만들기"), undefined, { timeout: 30000 });
}

const radio = async text => {
  must(await page.evaluate(t => {
    const l = [...document.querySelectorAll(".panel-options label.ant-radio-wrapper")].find(e => e.textContent.trim() === t);
    if (!l) return false; l.click(); return true;
  }, text), `라디오 없음: ${text}`);
  await wait(600);
};

async function pickDate(iso) {   // 달력에 그 달이 보일 때까지 이전/다음 달
  for (let i = 0; i < 15; i++) {
    const r = await page.evaluate(d => {
      const dd = document.querySelector(".ant-picker-dropdown:not(.ant-picker-dropdown-hidden)");
      if (!dd) return "none";
      const c = [...dd.querySelectorAll("td.ant-picker-cell-in-view")].find(t => t.title === d);
      if (c) {
        if (c.className.includes("disabled")) return "disabled";
        c.querySelector(".ant-picker-cell-inner").click(); return "ok";
      }
      const first = dd.querySelector("td.ant-picker-cell-in-view").title;
      const nav = [...dd.querySelectorAll(d < first ? ".ant-picker-header-prev-btn" : ".ant-picker-header-next-btn")]
        .find(b => getComputedStyle(b).visibility !== "hidden");
      if (!nav) return "nonav";
      nav.click(); return "nav";
    }, iso);
    await wait(600);
    if (r === "ok") return;
    must(r === "nav", `날짜 선택 실패 ${iso}: ${r}`);
  }
  throw new Error(`날짜 선택 실패 ${iso}`);
}

async function createReport(kind, from, to) {
  await openReport();
  await page.evaluate(() => {   // 생성 응답에서 보고서 ID 를 읽는다
    window.__rep = null;
    const of = window.fetch;
    window.fetch = async (...a) => {
      const r = await of(...a);
      try { const t = await r.clone().text(); if (t.includes('"requestReport"')) window.__rep = t; } catch {}
      return r;
    };
    const X = XMLHttpRequest.prototype, s = X.send;
    X.send = function () {
      this.addEventListener("load", () => { try { if (this.responseText.includes('"requestReport"')) window.__rep = this.responseText; } catch {} });
      return s.apply(this, arguments);
    };
  });
  await radio("기간 설정");
  await page.click('css:input[placeholder="시작일"]');
  await wait(800);
  await pickDate(from);
  await pickDate(to);
  const got = await page.evaluate(() => [...document.querySelectorAll(".ant-picker-range input")].map(i => i.value));
  must(got[0] === from && got[1] === to, `기간 불일치: ${got}`);
  await radio("일별");
  await page.evaluate(() => document.querySelector(".campaign-picker-dropdown-btn").click());
  await page.waitForFunction(() => document.querySelectorAll(".campaign-picker-menu-list-box .campaign-item").length > 0, undefined, { timeout: 30000 });
  await page.evaluate(() => { const i = document.querySelector(".campaign-picker-menu-list-buttons input"); if (!i.checked) i.click(); });
  await wait(1000);
  await page.evaluate(() => {
    const d = document.querySelector(".campaign-picker-menu-list-buttons").closest(".ant-dropdown");
    [...d.querySelectorAll("button")].find(b => b.textContent.trim() === "확인").click();
  });
  await wait(1200);
  const picked = await page.evaluate(() => document.querySelector(".campaign-picker-dropdown-btn").textContent.trim());
  must(picked === "모든 캠페인", `캠페인 전체 선택 안 됨: ${picked}`);
  await radio(LABEL[kind]);
  await page.evaluate(want => {
    const i = document.querySelector(".panel-options input[type=checkbox]");
    if (i && i.checked !== want) i.click();
  }, false);
  await wait(500);
  await page.evaluate(() => [...document.querySelectorAll("button")].find(b => b.textContent.trim() === "보고서 만들기").click());
  await page.waitForFunction(() => !!window.__rep, undefined, { timeout: 60000 });
  const raw = JSON.parse(await page.evaluate(() => window.__rep));
  const rep = (Array.isArray(raw) ? raw[0] : raw).data?.requestReport;
  must(rep && rep.id, `보고서 생성 실패: ${JSON.stringify(raw).slice(0, 300)}`);
  const n = iso => Number(iso.replace(/-/g, ""));
  must(rep.startDate === n(from) && rep.endDate === n(to) && rep.dateGroup === "daily" && rep.granularity === kind,
    `요청 내용 불일치: ${JSON.stringify(rep)}`);
  console.log(`[req] ${kind} #${rep.id} ${from}~${to} 캠페인 ${rep.campaignCount}개`);
  return String(rep.id);
}

const Q = "query ($reportType: ReportType!, $page: Int!, $pageSize: Int!, $duration: Int!, $onlyScheduledReport: Boolean) { reportList(data: {reportType: $reportType, page: $page, pageSize: $pageSize, duration: $duration, onlyScheduledReport: $onlyScheduledReport}) { reports { id status isLargeReport } } }";
async function waitDone(id) {
  const t0 = Date.now();
  while (Date.now() - t0 < 15 * 60_000) {
    const r = await page.fetch("/marketing-reporting/v2/graphql", {
      method: "POST", headers: { "content-type": "application/json" }, timeout: 30000,
      body: JSON.stringify({ query: Q, variables: { reportType: "pa", page: 1, pageSize: 10, duration: 90, onlyScheduledReport: false } }),
    });
    const o = typeof r.body === "string" ? JSON.parse(r.body) : r.body;
    const rep = o.data?.reportList?.reports.find(x => String(x.id) === id);
    if (rep && rep.status === "completed") { console.log(`[done] #${id} ${Math.round((Date.now() - t0) / 1000)}초`); return; }
    must(!rep || /progress|pending|request|queue|wait/i.test(rep.status), `보고서 상태 이상 #${id}: ${rep?.status}`);
    await wait(8000);
  }
  throw new Error(`TIMEOUT: 보고서 #${id} 15분 내 미완료`);
}

async function download(id, kind) {
  await openReport();   // 새로 열어 목록 갱신
  await page.waitForSelector(`css:[row-id="${id}"]`, { timeout: 30000, state: "attached" });
  const dlP = page.waitForEvent("download", { timeout: 180_000 });
  must(await page.evaluate(id => {
    const b = [...document.querySelectorAll(`[row-id="${id}"] button`)].find(b => b.textContent.trim() === "다운로드");
    if (!b) return false; setTimeout(() => b.click(), 50); return true;   // 파일 생성 중 페이지가 멈춰도 evaluate 는 바로 끝나게
  }, id), `다운로드 버튼 없음 #${id}`);
  const dl = await dlP;
  const out = `${P.dest}/${dl.suggestedFilename()}`;
  await dl.saveAs(out);
  console.log(`[ok] ${kind} → ${out} (${(await fs.stat(out)).size.toLocaleString()} bytes)`);
  return out;
}

function chunks(size) {   // 키워드 보고서는 기간이 길면 다운로드 중 페이지가 멈춰서 하루씩 나눈다
  const out = [], day = 864e5, end = Date.parse(P.to), iso = t => new Date(t).toISOString().slice(0, 10);
  for (let s = Date.parse(P.from); s <= end; s += size * day) out.push([iso(s), iso(Math.min(end, s + (size - 1) * day))]);
  return out;
}

let code = 0;
try {
  const files = { vendorItem: [], keyword: [], ...(P.have || {}) };
  for (const kind of P.reports || ["vendorItem", "keyword"]) {
    for (const [from, to] of chunks(kind === "keyword" ? 1 : 31)) {
      const id = await createReport(kind, from, to);
      await waitDone(id);
      files[kind].push(await download(id, kind));
    }
  }
  await fs.writeFile(`${DIR}/result.json`, JSON.stringify({ from: P.from, to: P.to, files }), "utf-8");
} catch (e) {
  console.log("[err]", e && e.message ? e.message : e);
  try { console.log("[url]", await page.url(), await page.screenshot({ path: `${DIR}/error.png` })); } catch {}
  code = 3;
}
await task.finish({ keep: [] });
process.exit(code);
