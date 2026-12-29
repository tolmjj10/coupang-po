/**
 * Cloudflare Pages Function
 * URL: /api/margin-state
 *
 * 마진테이블(margin.html) 공유 상태 저장소.
 * 기존 STATE_KV binding 재사용, 키만 분리.
 *
 * 원가 변경 날짜(originNDate / originDate, 'YYYY-MM-DD'):
 *  - 새 margin.html(client:'margin-v2')은 편집할 때 직접 날짜를 적고 원가(NEW)→원가로 넘긴다.
 *  - 값이 그대로인데 날짜가 빠진 행(날짜 기능 전에 연 탭, xlsx 초기화 등)은 이전 날짜를 이어 붙인다.
 *  - 날짜 기능 전에 연 탭이 원가(NEW)를 고치면 서버가 대신 날짜를 적고 이전 값을 원가로 넘긴다.
 *
 * ERP 원가 동기화(scripts/sync_erp_cost.py, client:'erp-sync')가 바꾼 행은 originNSrc:'erp'.
 * 동기화 전에 열어 둔 탭이 저장하면서 옛 원가(NEW)로 되돌리지 않게, 그런 저장은 동기화 값을 유지한다.
 * 프로코드(procode)·모델명(model)도 같은 동기화가 채운다. 필드가 아예 없는 저장(옛 탭)은 이전 값을 이어 붙인다.
 * 빈 소비자가(price)도 같은 동기화가 ERP 판매가로 채운다(priceSrc:'erp'). 채우기 전에 연 탭이 빈칸으로 저장해도 지우지 않는다.
 *
 * 저장 버전(rev): 저장할 때마다 서버가 새 rev 를 적는다.
 *  - client:'margin-v3'(저장 직전 서버 값과 병합하는 margin.html)·'erp-sync' 는 병합 기준 baseRev 가
 *    지금 rev 와 같아야 저장(다르면 409 → 다시 병합).
 *  - 그 밖의 저장(옛 탭, new.html 신제품 자동 추가)은 기존 행을 안 바꾸고 새 행만 붙인 경우만 받는다(아니면 409).
 *
 * 담당자 연동(client:'owner-sync', items:[{name, owner}]): 신제품 탭(new.html)에서 담당자를 바꾸면
 * 상품명이 같은 행의 담당자 칸만 서버가 직접 바꾼다(표 전체 저장이 아니라 다른 칸을 되돌릴 일 없음). 응답 {matched, updated}
 */
import { logChange } from './_changelog.js';

const KEY = 'margin_state';
const MAX_BYTES = 4 * 1024 * 1024;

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

function todayKST() {
  return new Date(Date.now() + 9 * 3600e3).toISOString().slice(0, 10);
}
function rowKey(r) {
  const sku = String(r?.sku ?? '').trim();
  if (/^\d+$/.test(sku)) return 's:' + sku;
  const name = String(r?.name ?? '').trim().toLowerCase();
  return name ? 'n:' + name : null;
}
function sameNum(a, b) {
  const na = a == null || a === '' ? null : Number(a);
  const nb = b == null || b === '' ? null : Number(b);
  return na === nb;
}

function emptyNum(v) {
  return v == null || v === '' || Number(v) === 0;
}

/* 이전 저장본(prevData)과 비교해 원가 날짜를 보존·기록한다. data.rows 를 직접 고친다. */
export function stampOriginDates(prevData, data, today = todayKST()) {
  const rows = Array.isArray(data) ? data : data?.rows;
  const prevRows = Array.isArray(prevData) ? prevData : prevData?.rows;
  if (!Array.isArray(rows) || !Array.isArray(prevRows)) return;
  const fromNewClient = !Array.isArray(data) && ['margin-v2', 'margin-v3', 'erp-sync'].includes(data?.client);
  const prevMap = new Map(), dup = new Set();
  for (const p of prevRows) {
    const k = rowKey(p);
    if (!k) continue;
    if (prevMap.has(k)) dup.add(k); else prevMap.set(k, p);
  }
  for (const r of rows) {
    if (!r || typeof r !== 'object') continue;
    const k = rowKey(r);
    if (!k || dup.has(k)) continue;
    const p = prevMap.get(k);
    if (!p) continue;
    // 프로코드·모델명(ERP 동기화로 채움): 그 열이 생기기 전에 연 탭·엑셀 업로드가 저장해도 지워지지 않게
    for (const f of ['procode', 'model']) {
      if (!(f in r) && p[f] != null && p[f] !== '') r[f] = p[f];
    }
    // 소비자가(ERP 판매가로 채운 값): 채우기 전에 연 탭은 그 행이 빈칸 → 채운 값 유지. 같은 값이면 출처 표시만 이어 붙임
    if (p.priceSrc === 'erp' && r.priceSrc !== 'erp' && !emptyNum(p.price)) {
      if (emptyNum(r.price)) { r.price = p.price; r.priceSrc = 'erp'; }
      else if (sameNum(r.price, p.price)) r.priceSrc = 'erp';
    }
    // 동기화 전 상태 그대로인 탭: 원가(NEW)=동기화 전 값(지금 원가), 날짜도 동기화 전 날짜 → 동기화 값 유지
    if (p.originNSrc === 'erp' && r.originNSrc !== 'erp' && !sameNum(r.originN, p.originN)
        && sameNum(r.originN, p.origin) && (r.originNDate ?? null) === (p.originDate ?? null)) {
      r.origin = p.origin;
      r.originN = p.originN;
      r.originNDate = p.originNDate;
      r.originNSrc = 'erp';
      if (p.originDate) r.originDate = p.originDate; else delete r.originDate;
      continue;
    }
    if (sameNum(r.originN, p.originN)) {
      if (r.originNDate == null && p.originNDate) r.originNDate = p.originNDate;
      if (r.originNSrc == null && p.originNSrc) r.originNSrc = p.originNSrc;
    } else if (!fromNewClient) {
      delete r.originNSrc;
      if (r.originN == null || r.originN === '') {
        delete r.originNDate;
      } else {
        if (p.originNDate !== today && p.originN != null && p.originN !== '' && sameNum(r.origin, p.origin)) {
          r.origin = p.originN;
          if (p.originNDate) r.originDate = p.originNDate; else delete r.originDate;
        }
        r.originNDate = today;
      }
    }
    if (sameNum(r.origin, p.origin) && r.originDate == null && p.originDate) r.originDate = p.originDate;
  }
}

/* 키 순서와 무관한 비교용 문자열 */
function canon(v) {
  if (v === undefined || v === null) return 'null';
  if (typeof v !== 'object') return JSON.stringify(v);
  if (Array.isArray(v)) return '[' + v.map(canon).join(',') + ']';
  return '{' + Object.keys(v).filter(k => v[k] !== undefined).sort()
    .map(k => JSON.stringify(k) + ':' + canon(v[k])).join(',') + '}';
}

/* 병합 기능 없는 화면(옛 탭)·스크립트의 저장: 기존 행을 하나도 바꾸지 않고 새 행만 붙인 경우만 받는다.
   (newproduct/new.html 의 신제품 자동 추가가 이 형태 — 방금 읽은 표 + 새 행)
   2026-12-17 11:43 예전에 열어 둔 탭이 표 전체를 저장해 혼요·플라밍 매입가, ERP 원가 동기화 등 67칸을 되돌린 사고 재발 방지. */
export function appendOnly(prevData, data) {
  const prevRows = Array.isArray(prevData) ? prevData : (Array.isArray(prevData?.rows) ? prevData.rows : []);
  const rows = Array.isArray(data) ? data : data?.rows;
  if (!Array.isArray(rows)) return { ok: false };
  const group = list => {
    const m = new Map();
    for (const r of list) {
      const k = rowKey(r);
      if (!k) continue;
      if (!m.has(k)) m.set(k, []);
      m.get(k).push(canon(r));
    }
    return m;
  };
  const pm = group(prevRows), nm = group(rows);
  for (const [k, list] of pm) {
    const got = nm.get(k);
    if (!got || got.length !== list.length || got.some((s, i) => s !== list[i])) return { ok: false, key: k };
  }
  const added = rows.filter(r => { const k = rowKey(r); return k && !pm.has(k); });
  const out = Array.isArray(prevData) ? { rows: [] } : { ...prevData };
  out.rows = prevRows.concat(added);
  return { ok: true, data: out, added: added.length };
}

/* 담당자 연동용 상품명 비교: 공백·대소문자 무시 */
const ownerNameKey = s => String(s ?? '').replace(/\s+/g, '').toLowerCase();

/* 신제품 탭에서 바꾼 담당자를 같은 상품명 행에 적용. 담당자 칸 말고는 안 건드린다. */
export function applyOwnerSync(prevData, items) {
  const rows = Array.isArray(prevData) ? prevData : prevData?.rows;
  if (!Array.isArray(rows)) return { matched: 0, updated: 0, data: prevData };
  const want = new Map();
  for (const it of Array.isArray(items) ? items.slice(0, 500) : []) {
    const k = ownerNameKey(it?.name);
    if (!k || typeof it.owner !== 'string' || it.owner.length > 20) continue;
    want.set(k, it.owner.trim());
  }
  let matched = 0, updated = 0;
  const out = rows.map(r => {
    const k = r && typeof r === 'object' ? ownerNameKey(r.name) : '';
    if (!k || !want.has(k)) return r;
    matched++;
    const owner = want.get(k);
    if (String(r.owner ?? '') === owner) return r;
    updated++;
    return { ...r, owner };
  });
  return { matched, updated, data: Array.isArray(prevData) ? out : { ...prevData, rows: out } };
}

function jsonResponse(obj, status) {
  return new Response(JSON.stringify(obj), {
    status, headers: { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' }
  });
}

export async function onRequestPost({ request, env, waitUntil }) {
  if (!env.STATE_KV) {
    return new Response('STATE_KV binding missing', { status: 500 });
  }
  let text = await request.text();
  if (text.length > MAX_BYTES) {
    return new Response('Payload too large', { status: 413 });
  }
  let data;
  try { data = JSON.parse(text); } catch (e) {
    return new Response('Invalid JSON', { status: 400 });
  }
  const prev = await env.STATE_KV.get(KEY);
  let prevData = null;
  try { prevData = prev ? JSON.parse(prev) : null; } catch (_) { prevData = null; }
  const client = data && !Array.isArray(data) ? data.client : undefined;
  const prevRev = prevData && !Array.isArray(prevData) ? prevData.rev : undefined;
  let ownerSync = null;
  if (client === 'owner-sync') {
    // 신제품 탭 담당자 연동: 담당자 칸만 바꿔 저장 (바뀐 게 없으면 저장 안 함)
    ownerSync = applyOwnerSync(prevData, data.items);
    if (!ownerSync.updated) return jsonResponse({ matched: ownerSync.matched, updated: 0 }, 200);
    data = ownerSync.data;
  } else if (client === 'margin-v3' || client === 'erp-sync') {
    // 저장 직전 서버 값과 병합한 화면·스크립트: 병합 기준(baseRev)이 지금 서버 버전과 같아야 저장
    if (prevRev && data.baseRev !== prevRev) {
      return jsonResponse({ error: 'stale', message: '그사이 다른 곳에서 저장됨 — 다시 병합해서 저장하세요', rev: prevRev }, 409);
    }
  } else if (prevData) {
    const r = appendOnly(prevData, data);
    if (!r.ok) {
      return jsonResponse({ error: 'outdated', message: '오래된 화면입니다. 새로고침(F5) 후 다시 저장해 주세요.' }, 409);
    }
    if (!r.added) return new Response('ok');  // 바뀐 것 없음 → 저장 안 함
    data = r.data;
  }
  try {
    if (prevData) stampOriginDates(prevData, data);
  } catch (_) { /* 날짜 보정 실패해도 저장은 그대로 */ }
  if (data && !Array.isArray(data)) {
    delete data.client;
    delete data.baseRev;
    data.rev = Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
  }
  text = JSON.stringify(data);
  await env.STATE_KV.put(KEY, text);
  // 변경이력에는 버전 표시(rev) 변화는 빼고 남김
  const noRev = v => (v && !Array.isArray(v) ? JSON.stringify({ ...v, rev: undefined }) : JSON.stringify(v));
  waitUntil(logChange(env, '상품 > 마진테이블', prevData ? noRev(prevData) : prev, noRev(data)));
  if (ownerSync) return jsonResponse({ matched: ownerSync.matched, updated: ownerSync.updated }, 200);
  return new Response('ok');
}
