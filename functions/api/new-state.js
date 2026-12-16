/**
 * Cloudflare Pages Function
 * URL: /api/new-state
 *
 * 신제품 관리(new.html) 공유 상태 저장소.
 * 기존 /api/state 와 동일한 KV binding(STATE_KV) 재사용, 키만 분리.
 *
 * 저장은 통째 덮어쓰기가 아니라 병합이다. 열린 탭이 예전 사본을 저장해도
 * 다른 사람이 그사이 입력한 값(상세페이지 URL 등)이 지워지지 않게 한다.
 * - base(그 탭이 마지막으로 받은 행)를 보내면: base → rows 사이에 그 탭이 바꾼 값만 최신 KV에 적용
 * - base 없이 보내는 구버전 탭: 행 id가 같으면 보낸 쪽에 없는 필드는 KV 값을 유지
 * 응답은 병합된 전체 상태(JSON)다.
 */
import { logChange } from './_changelog.js';

const KEY = 'new_state';
const MAX_BYTES = 2 * 1024 * 1024;

const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
const isPlain = v => v !== null && typeof v === 'object' && !Array.isArray(v);

function parseState(raw) {
  if (!raw) return null;
  let v;
  try { v = JSON.parse(raw); } catch { return null; }
  if (Array.isArray(v)) return { rows: v };
  return isPlain(v) && Array.isArray(v.rows) ? v : null;
}

/* 한 값의 3-way 병합: 이 탭이 바꾸지 않았으면 서버 값, 바꿨으면 이 탭 값. 객체는 키 단위로 내려간다. */
export function mergeValue(base, local, current) {
  if (same(local, base)) return current;
  if (isPlain(base) && isPlain(local) && isPlain(current)) {
    const out = { ...current };
    for (const k of new Set([...Object.keys(base), ...Object.keys(local)])) {
      const v = mergeValue(base[k], local[k], current[k]);
      if (v === undefined) delete out[k]; else out[k] = v;
    }
    return out;
  }
  return local;
}

const byId = rows => new Map(rows.filter(r => r && r.id).map(r => [r.id, r]));

export function mergeRows(base, local, current) {
  const B = byId(base), L = byId(local), C = byId(current);
  const merged = new Map();
  for (const [id, cur] of C) {
    if (B.has(id) && !L.has(id)) continue;                 // 이 탭에서 삭제
    merged.set(id, L.has(id) ? mergeValue(B.get(id), L.get(id), cur) : cur);
  }
  for (const [id, row] of L) {
    if (!B.has(id) && !C.has(id)) merged.set(id, row);     // 이 탭에서 새로 추가 (B엔 있고 C엔 없으면 다른 곳에서 삭제된 행)
  }

  // 순서: 이 탭에서 드래그로 바꿨으면 이 탭 순서, 아니면 서버 순서 + 새 행은 이 탭에서의 앞 행 뒤에 끼운다.
  const seen = ids => ids.filter(id => B.has(id) && L.has(id));
  const localOrder = seen(local.map(r => r && r.id));
  const reordered = !same(localOrder, seen(base.map(r => r && r.id)));
  const order = reordered
    ? [...local.map(r => r && r.id).filter(id => merged.has(id)), ...current.map(r => r && r.id).filter(id => merged.has(id) && !L.has(id))]
    : current.map(r => r && r.id).filter(id => merged.has(id));
  if (!reordered) {
    const isNew = r => r && r.id && !B.has(r.id) && !C.has(r.id);
    local.forEach((r, i) => {
      if (!isNew(r)) return;
      // 끝에 추가한 행(뒤에 기존 행이 없음)은 맨 뒤로
      if (local.slice(i + 1).every(n => !n || !n.id || isNew(n))) { order.push(r.id); return; }
      let at = 0;
      for (let j = i - 1; j >= 0; j--) {
        const k = order.indexOf(local[j] && local[j].id);
        if (k >= 0) { at = k + 1; break; }
      }
      order.splice(at, 0, r.id);
    });
  }
  const out = [...new Set(order)].map(id => merged.get(id));
  // id 없는 행(구버전 데이터)은 이 탭 것을 그대로 유지
  return out.concat(local.filter(r => !r || !r.id));
}

/* base 없는 구버전 탭: 보낸 행에 없는 필드는 서버 값을 유지 (필드 부재 ≠ 의도적 삭제) */
export function keepMissingFields(local, current) {
  const C = byId(current);
  return local.map(r => {
    const cur = r && r.id ? C.get(r.id) : null;
    if (!cur) return r;
    const out = { ...r };
    for (const k of Object.keys(cur)) if (!(k in out)) out[k] = cur[k];
    return out;
  });
}

export function mergeState(incoming, current) {
  const rows = Array.isArray(incoming.rows) ? incoming.rows : [];
  if (!current) {
    const { base, ...rest } = incoming;
    return { ...rest, rows };
  }
  const curRows = Array.isArray(current.rows) ? current.rows : [];
  const mergedRows = Array.isArray(incoming.base)
    ? mergeRows(incoming.base, rows, curRows)
    : keepMissingFields(rows, curRows);
  const union = (a, b) => [...new Set([...(Array.isArray(a) ? a : []), ...(Array.isArray(b) ? b : [])])];
  return {
    rows: mergedRows,
    imported: { ...(isPlain(current.imported) ? current.imported : {}), ...(isPlain(incoming.imported) ? incoming.imported : {}) },
    lastExcelProducts: Array.isArray(incoming.lastExcelProducts) ? incoming.lastExcelProducts
                     : (Array.isArray(current.lastExcelProducts) ? current.lastExcelProducts : null),
    tombstones: union(current.tombstones, incoming.tombstones)
  };
}

export async function onRequestGet({ env }) {
  if (!env.STATE_KV) {
    return new Response('STATE_KV binding missing', { status: 500 });
  }
  const raw = await env.STATE_KV.get(KEY);
  return new Response(raw || '[]', {
    headers: {
      'Content-Type': 'application/json; charset=utf-8',
      'Cache-Control': 'no-store'
    }
  });
}

export async function onRequestPost({ request, env, waitUntil }) {
  if (!env.STATE_KV) {
    return new Response('STATE_KV binding missing', { status: 500 });
  }
  const text = await request.text();
  if (text.length > MAX_BYTES) {
    return new Response('Payload too large', { status: 413 });
  }
  let incoming;
  try { incoming = JSON.parse(text); } catch (e) {
    return new Response('Invalid JSON', { status: 400 });
  }
  if (Array.isArray(incoming)) incoming = { rows: incoming };
  if (!isPlain(incoming) || !Array.isArray(incoming.rows)) {
    return new Response('rows 배열이 필요합니다', { status: 400 });
  }
  const prev = await env.STATE_KV.get(KEY);
  const merged = JSON.stringify(mergeState(incoming, parseState(prev)));
  await env.STATE_KV.put(KEY, merged);
  waitUntil(logChange(env, '상품 > 신제품', prev, merged));
  return new Response(merged, {
    headers: {
      'Content-Type': 'application/json; charset=utf-8',
      'Cache-Control': 'no-store'
    }
  });
}
