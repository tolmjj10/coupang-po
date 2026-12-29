/**
 * /api/ads-actions — 광고 분석 탭의 '조치 기록' (STATE_KV 'ads_actions')
 *
 * 전체 덮어쓰기는 받지 않는다. 한 건씩 추가·수정·삭제만 받아서,
 * 오래 열어 둔 화면이 저장해도 다른 사람이 남긴 기록이 지워지지 않는다.
 *   POST { op:'add', rec } | { op:'edit', id, rec } | { op:'del', id }  → 최신 목록
 * 삭제는 deletedAt 만 찍고 남겨 둔다 (복구용).
 */
import { logChange, safeParse } from './_changelog.js';

const KEY = 'ads_actions';
const MAX_BODY = 8 * 1024;
const LIMIT = { cid: 30, camp: 200, item: 300, kw: 120, type: 30, before: 60, after: 60, memo: 500, by: 30 };

const json = (v, status = 200) => new Response(JSON.stringify(v), {
  status, headers: { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' }
});
const alive = list => list.filter(r => !r.deletedAt);

function clean(rec) {
  const out = {};
  for (const [k, n] of Object.entries(LIMIT)) if (rec[k] !== undefined) out[k] = String(rec[k] ?? '').trim().slice(0, n);
  if (rec.date !== undefined) out.date = String(rec.date);
  if (rec.target !== undefined) out.target = Math.max(0, Math.round(Number(rec.target) || 0));
  return out;
}
const validDate = d => /^\d{4}-\d{2}-\d{2}$/.test(d) && !isNaN(Date.parse(d));

async function load(env) {
  const raw = await env.STATE_KV.get(KEY);
  if (!raw) return { raw, list: [] };
  const list = safeParse(raw, null);
  if (!Array.isArray(list)) throw new Error('저장된 기록을 읽을 수 없습니다');   // 손상된 값을 빈 목록으로 덮어쓰지 않는다
  return { raw, list };
}

export async function onRequestGet({ env }) {
  if (!env.STATE_KV) return json({ error: 'STATE_KV binding missing' }, 500);
  try { return json(alive((await load(env)).list)); } catch (e) { return json({ error: e.message }, 500); }
}

export async function onRequestPost({ request, env, waitUntil }) {
  if (!env.STATE_KV) return json({ error: 'STATE_KV binding missing' }, 500);
  const text = await request.text();
  if (text.length > MAX_BODY) return json({ error: '내용이 너무 깁니다' }, 413);
  const b = safeParse(text, null);
  if (!b || typeof b !== 'object') return json({ error: 'Invalid JSON' }, 400);
  let cur;
  try { cur = await load(env); } catch (e) { return json({ error: e.message }, 500); }
  const list = cur.list.map(r => ({ ...r })), now = new Date().toISOString();

  if (b.op === 'add') {
    const r = clean(b.rec || {});
    if (!r.cid || !r.type || !validDate(r.date || '')) return json({ error: '캠페인, 조치 종류, 날짜가 필요합니다' }, 400);
    list.push({ id: crypto.randomUUID(), ...r, createdAt: now });
  } else if (b.op === 'edit' || b.op === 'del') {
    const r = list.find(x => x.id === b.id && !x.deletedAt);
    if (!r) return json({ error: '이미 삭제된 기록입니다' }, 404);
    if (b.op === 'del') r.deletedAt = now;
    else {
      const p = clean(b.rec || {});
      if ((p.date !== undefined && !validDate(p.date)) || p.type === '' || p.cid === '') return json({ error: '날짜 또는 조치 종류가 올바르지 않습니다' }, 400);
      Object.assign(r, p, { updatedAt: now });
    }
  } else return json({ error: 'op 이 올바르지 않습니다' }, 400);

  await env.STATE_KV.put(KEY, JSON.stringify(list));
  const named = l => JSON.stringify(alive(l).map(({ createdAt, updatedAt, cid, target, item, ...r }) => ({ ...r, name: `${r.kw ? r.kw + ' · ' : ''}${r.camp || cid}`.replace(/\[/g, '').replace(/\]/g, ' ') })));
  waitUntil(logChange(env, '광고 > 광고 분석', named(cur.list), named(list)));
  return json(alive(list));
}
