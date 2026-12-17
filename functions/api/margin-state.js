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
  const fromNewClient = !Array.isArray(data) && (data?.client === 'margin-v2' || data?.client === 'erp-sync');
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
  try {
    if (prev) stampOriginDates(JSON.parse(prev), data);
    if (data && !Array.isArray(data)) delete data.client;
    text = JSON.stringify(data);
  } catch (_) { /* 날짜 보정 실패해도 저장은 그대로 */ }
  await env.STATE_KV.put(KEY, text);
  waitUntil(logChange(env, '상품 > 마진테이블', prev, text));
  return new Response('ok');
}
