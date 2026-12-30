/**
 * 쿠팡 광고센터 > 매출 성장 캠페인의 설정 입찰가 조회 (읽기 전용, 설정은 바꾸지 않는다)
 *   캠페인 → 광고그룹(검색·비검색 입찰가, 목표 광고수익률) → 상품 → 등록 키워드별 입찰가·제외 키워드
 * 설정: settlement_files/ads/bids_params.json {camps:[캠페인ID]}  ← scripts/refresh_ads.py 가 만든다
 * 결과: settlement_files/ads/bids_raw.json {camps:{캠페인ID:{ai,b,on,s,n,roas,kw,neg}}, fail:[...]}
 * 로그인은 fetch_ads.mjs 가 만들어 둔 세션을 쓰고, 풀려 있으면 광고센터 로그인 버튼까지만 누른다.
 */
import fs from "node:fs/promises";

const DIR = "C:/Users/admin/Desktop/17. claude/po/settlement_files/ads";
const URL_DASH = "https://advertising.coupang.com/marketing/dashboard/sales?_cap_client=SUPPLIERHUB";
const NAME = "쿠팡 광고 입찰가 자동";
const { camps } = JSON.parse(await fs.readFile(`${DIR}/bids_params.json`, "utf-8"));

const entry = (await listTaskSpaces()).find(s => s.name === NAME);
const task = !entry ? await createTaskSpace(NAME)
  : entry.ownership === "user" ? await claimTaskSpace(NAME)
  : entry.ownership === "agentDelegatedToUser" ? await takeOverTaskSpace(NAME)
  : await useTaskSpace(NAME);
const page = await task.newPage();
const wait = ms => page.waitForTimeout(ms);

try {
  await page.goto(URL_DASH, { timeout: 60000 });
  await wait(2500);
  if (/login/i.test(await page.url())) {
    await page.click('role:button[name="로그인하기"]');
    await wait(1500);
    await page.evaluate(() => { const l = [...document.querySelectorAll("[role=dialog] label, .ant-modal label")].find(e => e.textContent.includes("한국")); if (l) l.click(); });
    await wait(500);
    await page.evaluate(() => { const b = [...document.querySelectorAll("button")].find(x => x.textContent.trim() === "광고센터로 가기"); if (b) b.click(); });
    await wait(7000);
  }
  if (/login/i.test(await page.url())) throw new Error("LOGIN_FAILED: 광고센터 로그인 안 됨");

  const out = { camps: {}, fail: [] };
  const call = async (path, body) => {
    for (let i = 0; ; i++) {
      try {
        const r = await page.fetch("/marketing/tetris-api/" + path, body ? { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify(body), timeout: 20000 } : { timeout: 20000 });
        if (r.status !== 200) throw new Error(`${path} ${r.status}`);
        return JSON.parse(r.body);
      } catch (e) { if (i >= 2) throw e; await wait(1500 * (i + 1)); }
    }
  };
  const uniq = a => [...new Set(a.filter(v => v > 0))].sort((x, y) => x - y);
  async function one(cid) {
    const groups = (await call(`${cid}/groups?page=0&pageSize=100`)).groups.filter(g => g.isActive && !g.isDeleted);
    const cpc = groups.filter(g => g.targetType !== "roas"), kw = {}, neg = new Set();
    for (const g of groups) {
      if (!g.hasKeywords) continue;
      for (let p = 0; ; p++) {
        const { ads } = await call(`${g.adNodeId}/ads`, { isDeleted: false, pagination: { page: p, size: 100 }, sortedBy: "ID", isSortDesc: true });
        for (const a of ads.filter(a => a.isActive && !a.isDeleted)) for (const k of await call(`ad/keywords/${a.adNodeId}`)) {
          if (k.isDeleted) continue;
          if (k.type === "NEGATIVE") neg.add(k.keyword);
          else if (k.pricing > 0 && k.auditStatus === "APPROVED") (kw[k.keyword] ||= new Set()).add(k.pricing);
        }
        if (ads.length < 100) break;
      }
    }
    // s=검색(스마트타겟팅) 입찰가, n=비검색 입찰가, roas=목표 광고수익률. 그룹·상품마다 다르면 여러 값
    const i = info[cid];
    out.camps[cid] = { ...(i && { ai: i.ai, b: i.b, on: i.on }), s: uniq(cpc.map(g => g.smartTargetingPrice ?? g.price)), n: uniq(cpc.map(g => g.price)), roas: uniq(groups.filter(g => g.targetType === "roas").map(g => g.roasTarget)),
      kw: Object.fromEntries(Object.entries(kw).map(([k, v]) => [k, uniq([...v])])), neg: [...neg] };
  }
  // 캠페인 목록: ai=AI(목표 광고수익률) 광고 여부, b=일예산, on=지금 켜져 있는지
  const info = {};
  for (let p = 0; ; p++) {
    const { campaigns, pageInfo } = await call("campaigns", { isDeleted: false, pagination: { page: p, size: 100 }, sortedBy: "ID", isSortDesc: true });
    for (const c of campaigns) info[c.id] = { ai: c.targetType === "roas" ? 1 : 0, b: c.budget || 0, on: c.isActive && !/EXPIRED|ALL_AD_GROUPS/.test(c.servingStatus?.status || "") ? 1 : 0 };
    if (!pageInfo?.hasNextPage) break;
  }
  const q = [...camps];
  await Promise.all([0, 1, 2].map(async () => {   // 동시에 3개까지만
    for (let c; (c = q.shift());) try { await one(c); } catch (e) { out.fail.push([c, String(e.message || e).slice(0, 120)]); }
  }));
  await fs.writeFile(`${DIR}/bids_raw.json`, JSON.stringify(out), "utf-8");
  console.log(`[입찰가] 캠페인 ${Object.keys(out.camps).length}/${camps.length}개, 실패 ${out.fail.length}개`);
} finally {
  await task.finish({ keep: [] });
}
