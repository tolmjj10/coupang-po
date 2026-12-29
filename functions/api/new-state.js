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
 * - base 없이 보내는 구버전 탭: 최근 저장본 중 가장 가까운 것을 base로 추정해 같은 방식으로 병합
 * 응답은 병합된 전체 상태(JSON)다.
 *
 * 담당자 연동(op:'manager-sync', items:[{name, manager}]): 마진테이블(margin.html)에서 담당자를 바꾸면
 * 전산명(realName)이 같은 행의 담당자 칸만 서버가 직접 바꾼다. 응답 {matched, updated}
 */
import { logChange } from './_changelog.js';

const KEY = 'new_state';
const HIST_KEY = 'new_state_hist';
const HIST_MAX = 15;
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

/* 두 행 목록이 얼마나 다른지 (다른 필드 수, 한쪽에만 있는 행은 크게) */
function rowsDistance(a, b) {
  const A = byId(a), B = byId(b);
  let d = 0;
  for (const id of new Set([...A.keys(), ...B.keys()])) {
    const x = A.get(id), y = B.get(id);
    if (!x || !y) { d += 10; continue; }
    for (const k of new Set([...Object.keys(x), ...Object.keys(y)])) if (!same(x[k], y[k])) d++;
  }
  return d;
}

/* 구버전 탭은 base를 안 보낸다 → 최근 저장본 중 보낸 사본과 가장 가까운 것을 그 탭의 base로 본다 (동점이면 최신) */
export function pickLegacyBase(rows, candidates) {
  let best = null, bestD = Infinity;
  for (const c of candidates) {
    if (!Array.isArray(c)) continue;
    const d = rowsDistance(c, rows);
    if (d < bestD) { best = c; bestD = d; }
  }
  return best;
}

export function mergeState(incoming, current, history = []) {
  const rows = Array.isArray(incoming.rows) ? incoming.rows : [];
  if (!current) {
    const { base, ...rest } = incoming;
    return { ...rest, rows };
  }
  const curRows = Array.isArray(current.rows) ? current.rows : [];
  let mergedRows;
  if (Array.isArray(incoming.base)) {
    mergedRows = mergeRows(incoming.base, rows, curRows);
  } else {
    // 구버전 탭: 추정 base로 3-way 병합. 그 탭이 지운 행은 삭제 기록(tombstones)에 이름이 있을 때만 지운다.
    const local = keepMissingFields(rows, curRows);
    const L = new Set(local.filter(r => r && r.id).map(r => r.id));
    const C = new Set(curRows.filter(r => r && r.id).map(r => r.id));
    const tomb = new Set((Array.isArray(incoming.tombstones) ? incoming.tombstones : []).map(s => String(s || '').trim()).filter(Boolean));
    const deletedHere = r => [r.realName, r.regName].some(n => tomb.has(String(n || '').trim()));
    const base = (pickLegacyBase(local, [curRows, ...history]) || curRows)
      .filter(r => !(r && r.id && !L.has(r.id) && C.has(r.id) && !deletedHere(r)));
    mergedRows = mergeRows(base, local, curRows);
  }
  const union = (a, b) => [...new Set([...(Array.isArray(a) ? a : []), ...(Array.isArray(b) ? b : [])])];
  return {
    rows: mergedRows,
    imported: { ...(isPlain(current.imported) ? current.imported : {}), ...(isPlain(incoming.imported) ? incoming.imported : {}) },
    lastExcelProducts: Array.isArray(incoming.lastExcelProducts) ? incoming.lastExcelProducts
                     : (Array.isArray(current.lastExcelProducts) ? current.lastExcelProducts : null),
    tombstones: union(current.tombstones, incoming.tombstones)
  };
}

/* 담당자 연동용 상품명 비교: 공백·대소문자 무시 */
const nameKey = s => String(s ?? '').replace(/\s+/g, '').toLowerCase();

/* 마진테이블에서 바꾼 담당자를 전산명이 같은 행에 적용. 담당자 칸 말고는 안 건드린다. */
export function applyManagerSync(state, items) {
  const want = new Map();
  for (const it of Array.isArray(items) ? items.slice(0, 500) : []) {
    const k = nameKey(it?.name);
    if (!k || typeof it.manager !== 'string' || it.manager.length > 20) continue;
    want.set(k, it.manager.trim());
  }
  let matched = 0, updated = 0;
  const rows = state.rows.map(r => {
    const k = isPlain(r) ? nameKey(r.realName) : '';
    if (!k || !want.has(k)) return r;
    matched++;
    const manager = want.get(k);
    if (String(r.manager ?? '') === manager) return r;
    updated++;
    return { ...r, manager };
  });
  return { matched, updated, state: { ...state, rows } };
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
  if (isPlain(incoming) && incoming.op === 'manager-sync') {
    // 마진테이블 담당자 연동: 담당자 칸만 바꿔 저장 (바뀐 게 없으면 저장 안 함)
    const json = obj => new Response(JSON.stringify(obj), {
      headers: { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' }
    });
    const [prev, histRaw] = await Promise.all([env.STATE_KV.get(KEY), env.STATE_KV.get(HIST_KEY)]);
    const prevState = parseState(prev);
    if (!prevState) return json({ matched: 0, updated: 0 });
    const r = applyManagerSync(prevState, incoming.items);
    if (!r.updated) return json({ matched: r.matched, updated: 0 });
    const merged = JSON.stringify(r.state);
    await env.STATE_KV.put(KEY, merged);
    let history = [];
    try { const h = JSON.parse(histRaw || '[]'); if (Array.isArray(h)) history = h.filter(Array.isArray); } catch {}
    if (!history.length) history = [prevState.rows];
    waitUntil(env.STATE_KV.put(HIST_KEY, JSON.stringify([r.state.rows, ...history].slice(0, HIST_MAX))));
    waitUntil(logChange(env, '상품 > 신제품', prev, merged));
    return json({ matched: r.matched, updated: r.updated });
  }
  if (Array.isArray(incoming)) incoming = { rows: incoming };
  if (!isPlain(incoming) || !Array.isArray(incoming.rows)) {
    return new Response('rows 배열이 필요합니다', { status: 400 });
  }
  const [prev, histRaw] = await Promise.all([env.STATE_KV.get(KEY), env.STATE_KV.get(HIST_KEY)]);
  let history = [];
  try { const h = JSON.parse(histRaw || '[]'); if (Array.isArray(h)) history = h.filter(Array.isArray); } catch {}
  const prevState = parseState(prev);
  const mergedState = mergeState(incoming, prevState, history);
  const merged = JSON.stringify(mergedState);
  await env.STATE_KV.put(KEY, merged);
  // 최근 저장본(행만) 보관 → 구버전 탭의 base 추정용
  if (!history.length && prevState) history = [prevState.rows];
  if (!history.length || !same(history[0], mergedState.rows)) {
    waitUntil(env.STATE_KV.put(HIST_KEY, JSON.stringify([mergedState.rows, ...history].slice(0, HIST_MAX))));
  }
  waitUntil(logChange(env, '상품 > 신제품', prev, merged));
  return new Response(merged, {
    headers: {
      'Content-Type': 'application/json; charset=utf-8',
      'Cache-Control': 'no-store'
    }
  });
}
