/**
 * Cloudflare Pages Function
 * URL: /api/ppm-data
 *
 * PPM 탭에 업로드된 월별 일간종합성과지표 집계(ppmStore + ppmFileLog)를 KV에 저장해
 * 다른 사용자도 동일한 월별 데이터를 보도록 공유.
 */
const KEY = 'ppm_data';
const MAX_BYTES = 8 * 1024 * 1024;  // 8MB

export async function onRequestGet({ env }) {
  if (!env.STATE_KV) return new Response('STATE_KV binding missing', { status: 500 });
  const raw = await env.STATE_KV.get(KEY);
  return new Response(raw || 'null', {
    headers: {
      'Content-Type': 'application/json; charset=utf-8',
      'Cache-Control': 'no-store'
    }
  });
}

export async function onRequestPost({ request, env }) {
  if (!env.STATE_KV) return new Response('STATE_KV binding missing', { status: 500 });
  const text = await request.text();
  if (text.length > MAX_BYTES) return new Response('Payload too large', { status: 413 });
  try { JSON.parse(text); } catch (e) {
    return new Response('Invalid JSON', { status: 400 });
  }
  await env.STATE_KV.put(KEY, text);
  return new Response('ok');
}
