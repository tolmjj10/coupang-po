/**
 * Cloudflare Pages Function
 * URL: /api/margin-sync
 *
 * ERP 원가 → 마진테이블 원가(NEW) 동기화 기록. scripts/sync_erp_cost.py 가 매일 아침 POST,
 * margin.html 은 그날 기록이 있으면 '오늘 바뀐 원가' 팝업을 띄운다.
 * 형식: [{ date:'YYYY-MM-DD', ts, file, changes:[{sku,name,before,after}] }, ...] (최신 먼저, 최대 60건)
 */
const KEY = 'margin_erp_sync_log';
const MAX_ENTRIES = 60;

export async function onRequestGet({ env }) {
  if (!env.STATE_KV) return new Response('STATE_KV binding missing', { status: 500 });
  const raw = await env.STATE_KV.get(KEY);
  return new Response(raw || '[]', {
    headers: { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' }
  });
}

export async function onRequestPost({ request, env }) {
  if (!env.STATE_KV) return new Response('STATE_KV binding missing', { status: 500 });
  let entry;
  try { entry = JSON.parse(await request.text()); } catch {
    return new Response('Invalid JSON', { status: 400 });
  }
  if (!entry || typeof entry !== 'object' || !/^\d{4}-\d{2}-\d{2}$/.test(entry.date || '') || !Array.isArray(entry.changes)) {
    return new Response('date, changes 필요', { status: 400 });
  }
  let log = [];
  try { log = JSON.parse((await env.STATE_KV.get(KEY)) || '[]'); } catch { log = []; }
  if (!Array.isArray(log)) log = [];
  log.unshift({ ...entry, ts: entry.ts || new Date().toISOString() });
  await env.STATE_KV.put(KEY, JSON.stringify(log.slice(0, MAX_ENTRIES)));
  return new Response('ok');
}
