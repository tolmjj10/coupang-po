/**
 * Cloudflare Pages Function
 * URL: /api/site-history
 *
 * SKU별 사이트 변경 이력(날짜별). price 대시보드에서 날짜 하루만 골라 볼 때 그날의 사이트를 보여 준다.
 * 최신 사이트는 계속 /api/site-map 이 기준 (upload_sites.py 호환).
 *
 * 형식: { "12846215": { "0000-00-00": "오아스토어팜", "2026-12-23": "품절" }, ... }
 *   - 날짜 = 그날부터 적용, 다음 변경 전까지 유지.  "" = 사이트 지정 없음.
 *   - "0000-00-00" = 첫 변경 전 값(기준값).
 *
 * POST { ops: [{ sku, date, site } | { sku, date, del: true }] }
 *   → 서버에서 지금 저장된 값에 op 만 적용해 저장(동시에 다른 SKU 를 고쳐도 서로 덮어쓰지 않음), 전체를 돌려준다.
 */
const KEY = 'site_history';
const MAX_BYTES = 4 * 1024 * 1024;
const MAX_OPS = 200;
const DATE_RE = /^\d{4}-\d{2}-\d{2}$/;

const jsonResponse = (text, status = 200) => new Response(text, {
  status,
  headers: { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' },
});

export async function onRequestGet({ env }) {
  if (!env.STATE_KV) return new Response('STATE_KV binding missing', { status: 500 });
  const raw = await env.STATE_KV.get(KEY);
  return jsonResponse(raw || '{}');
}

export async function onRequestPost({ request, env }) {
  if (!env.STATE_KV) return new Response('STATE_KV binding missing', { status: 500 });
  const text = await request.text();
  if (text.length > 256 * 1024) return new Response('Payload too large', { status: 413 });
  let body;
  try { body = JSON.parse(text); } catch (e) { return new Response('Invalid JSON', { status: 400 }); }
  const ops = body && Array.isArray(body.ops) ? body.ops : null;
  if (!ops || !ops.length || ops.length > MAX_OPS) return new Response('ops required', { status: 400 });

  // 검증 먼저 (하나라도 잘못되면 아무것도 저장하지 않음)
  const clean = [];
  for (const op of ops) {
    const sku = String((op && op.sku) || '').trim();
    const date = String((op && op.date) || '');
    if (!sku || sku.length > 40 || !DATE_RE.test(date)) return new Response('invalid op', { status: 400 });
    if (op.del) clean.push({ sku, date, del: true });
    else clean.push({ sku, date, site: String(op.site == null ? '' : op.site).trim().slice(0, 100) });
  }

  const raw = await env.STATE_KV.get(KEY);
  let hist = {};
  try { hist = raw ? JSON.parse(raw) : {}; } catch (e) { hist = {}; }
  if (!hist || typeof hist !== 'object' || Array.isArray(hist)) hist = {};

  for (const op of clean) {
    if (op.del) {
      if (hist[op.sku]) {
        delete hist[op.sku][op.date];
        if (!Object.keys(hist[op.sku]).length) delete hist[op.sku];
      }
    } else {
      if (!hist[op.sku] || typeof hist[op.sku] !== 'object') hist[op.sku] = {};
      hist[op.sku][op.date] = op.site;
    }
  }

  const out = JSON.stringify(hist);
  if (out.length > MAX_BYTES) return new Response('History too large', { status: 413 });
  await env.STATE_KV.put(KEY, out);
  return jsonResponse(out);
}
