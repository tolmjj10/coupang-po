/**
 * Cloudflare Pages Function
 * URL: /api/inbound-ledger
 *
 * 발주 탭 입고액 원장 — 발주번호별로 그날 리스트에서 정한 입고 금액을 누적 보관.
 * 발주리스트(PO_SKU_LIST)는 매일 바뀌고 /api/state의 입고수량은 리스트가 바뀌면 리셋되므로,
 * 월 누적 입고액(성장장려금 구간 추적용)을 보려면 별도 원장이 필요하다.
 *
 * entries: { "<발주번호>": { d: 리스트 날짜 YYYY-MM-DD, due: 입고예정일, amt: 입고금액(VAT 포함),
 *                             ex: VAT 제외, ce: 가전디지털 VAT 제외, n: 입고 SKU 수, at: 저장 ms } }
 * POST는 전체 덮어쓰기가 아니라 발주번호 단위 병합 (여러 탭/팀원이 동시에 열어도 서로 지우지 않음).
 */
const KEY = 'inbound_ledger_v1';
const MAX_BYTES = 10 * 1024 * 1024;

async function readLedger(env) {
  const raw = await env.STATE_KV.get(KEY);
  if (!raw) return { entries: {} };
  try {
    const o = JSON.parse(raw);
    return (o && typeof o === 'object' && o.entries) ? o : { entries: {} };
  } catch { return { entries: {} }; }
}

const json = (obj, status = 200) => new Response(JSON.stringify(obj), {
  status, headers: { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' },
});

export async function onRequestGet({ env }) {
  if (!env.STATE_KV) return new Response('STATE_KV binding missing', { status: 500 });
  return json(await readLedger(env));
}

export async function onRequestPost({ request, env }) {
  if (!env.STATE_KV) return new Response('STATE_KV binding missing', { status: 500 });
  const text = await request.text();
  if (text.length > MAX_BYTES) return new Response('Payload too large', { status: 413 });
  let body;
  try { body = JSON.parse(text); } catch { return new Response('Invalid JSON', { status: 400 }); }
  const incoming = body && body.entries;
  if (!incoming || typeof incoming !== 'object') return new Response('entries required', { status: 400 });

  const led = await readLedger(env);
  let changed = 0;
  for (const [po, e] of Object.entries(incoming)) {
    if (!/^[\w-]{1,40}$/.test(po) || !e || typeof e !== 'object') continue;
    if (!/^\d{4}-\d{2}-\d{2}$/.test(String(e.d || ''))) continue;
    const prev = led.entries[po];
    if (prev && Number(prev.at || 0) > Number(e.at || 0)) continue;  // 더 최신 값이 이미 있으면 유지
    led.entries[po] = {
      d: e.d,
      due: /^\d{4}-\d{2}-\d{2}$/.test(String(e.due || '')) ? e.due : '',
      amt: Math.round(Number(e.amt) || 0),
      ex: Math.round(Number(e.ex) || 0),
      ce: Math.round(Number(e.ce) || 0),
      n: Math.round(Number(e.n) || 0),
      at: Number(e.at) || Date.now(),
    };
    changed++;
  }
  if (changed) {
    // 입고예정일(없으면 리스트 날짜)이 120일 지난 발주는 정리 — 실입고 데이터가 이미 대체함
    const cutoff = new Date(Date.now() - 120 * 864e5).toISOString().slice(0, 10);
    for (const [po, e] of Object.entries(led.entries)) {
      if ((e.due || e.d || '') < cutoff) delete led.entries[po];
    }
    led.updated_at = new Date().toISOString();
    await env.STATE_KV.put(KEY, JSON.stringify(led));
  }
  return json({ ok: true, changed });
}
