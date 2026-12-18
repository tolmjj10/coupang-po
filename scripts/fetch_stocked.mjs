/**
 * 쿠팡 서플라이어 허브 > 정산 > 일반매입계정 > 입고상세내역 엑셀 자동 다운로드
 *   당월 1일~오늘 (매월 1~5일은 전월 전체도) → settlement_files/stocked/Coupang_Stocked_Data_List(...).xlsx
 * 이어서 scripts/build_stocked.py 가 data/stocked/<YYYY-MM>.json 으로 변환.
 *
 * 실행: ego-browser nodejs -e "await import('file:///C:/Users/admin/Desktop/17. claude/po/scripts/fetch_stocked.mjs')"
 * 로그인 세션은 ego 프로필에 유지됨(로켓 지표 자동 다운로드와 같은 세션). 세션이 없으면 exit 2.
 * 일반매입계정 주소를 바로 열면 대시보드로 튕기므로, 대시보드에서 페이지 안 이동으로 들어간다.
 */
import fs from "node:fs/promises";

const DEST = "C:/Users/admin/Desktop/17. claude/po/settlement_files/stocked";
const HOME = "https://supplier.coupang.com/dashboard/KR";
const NAME = "입고상세 자동";

const pad = n => String(n).padStart(2, "0");
const iso = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
function ranges(now = new Date()) {
  const out = [[iso(new Date(now.getFullYear(), now.getMonth(), 1)), iso(now)]];
  if (now.getDate() <= 5) {
    const s = new Date(now.getFullYear(), now.getMonth() - 1, 1);
    const e = new Date(now.getFullYear(), now.getMonth(), 0);
    out.unshift([iso(s), iso(e)]);
  }
  return out;
}

const entry = (await listTaskSpaces()).find(s => s.name === NAME);
const task = !entry ? await createTaskSpace(NAME)
  : entry.ownership === "user" ? await claimTaskSpace(NAME)
  : entry.ownership === "agentDelegatedToUser" ? await takeOverTaskSpace(NAME)
  : await useTaskSpace(NAME);
const page = await task.newPage();
let code = 0;
try {
  await page.goto(HOME);
  if (/\/login/i.test(await page.url())) {
    console.log("[skip] 서플라이어 허브 로그인 필요 (로켓 지표 자동 다운로드가 08:30에 로그인함)");
    code = 2;
  } else {
    await fs.mkdir(DEST, { recursive: true });
    // 정산 > 일반매입계정 (페이지 안 이동이어야 열림)
    await page.evaluate(() => { location.href = "/scm/settlement/general/purchase/account"; });
    await page.waitForURL(/settlement\/general\/purchase\/account/, { timeout: 30000 });
    for (const [from, to] of ranges()) {
      await page.evaluate(({ from, to }) => {
        location.href = `/scm/receive/detail?page=1&startDate=${from}&endDate=${to}&requestSeq=&vendorPaymentInfoSeq=`;
      }, { from, to });
      await page.waitForURL(/receive\/detail/, { timeout: 30000 });
      await page.waitForSelector("#excelDownload", { timeout: 30000 });
      const head = await page.evaluate(() => {
        const t = [...document.querySelectorAll("table tr")].map(tr => [...tr.querySelectorAll("td")].map(c => c.innerText.trim()));
        return (t.find(r => r.length === 4) || []).join(" / ");
      });
      const dlP = page.waitForEvent("download", { timeout: 120_000 });
      await page.click("#excelDownload", { label: "입고상세 다운로드" });
      const dl = await dlP;
      const out = `${DEST}/${dl.suggestedFilename()}`;
      await dl.saveAs(out);
      const st = await fs.stat(out);
      console.log(`[ok] ${from}~${to}  합계(총단가/공급가/세액/건수) ${head}  → ${out} (${st.size.toLocaleString()} bytes)`);
    }
  }
} catch (e) {
  console.log("[err]", e && e.message ? e.message : e);
  code = 3;
}
await task.finish({ keep: [] });
process.exit(code);
