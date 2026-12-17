"""ERP 원가 → 마진테이블 원가(NEW) 동기화.

매일 아침 run_daily.py 가 일일판매량을 만들기 전에 실행한다.
  python scripts/sync_erp_cost.py "data/제품 현황 조회_YYYY-MM-DD.xlsx" [--dry-run]

- ERP '제품 현황 조회' 엑셀(제품유형 전체)의 제품명 → 원가를 읽는다.
- 마진테이블(/api/margin-state)의 상품명과 같은 제품의 원가가 원가(NEW)와 다르면:
    원가 ← 지금 원가(NEW) (날짜도 같이; 오늘 이미 바뀐 값이면 옮기지 않음)
    원가(NEW) ← ERP 원가, originNDate = 오늘, originNSrc = 'erp'
- 바뀐 목록은 /api/margin-sync 에 남긴다 → margin.html 이 그날 팝업으로 보여 준다.
- 같은 제품의 ERP 상품코드 → 프로코드(procode), 모델명 → model 도 채운다 (2026-12-17~).
  발주리스트(SKU→프로코드)와 마진테이블 팝오버가 이 값을 쓴다 → GitHub 마진테이블.xlsx 불필요.
  ERP에 없는 상품(묶음상품 등)은 기존 값/직접 입력값을 그대로 둔다.
- 소비자가(price)가 비어 있는 행(주로 신제품)은 ERP 판매가로 채운다 (2026-12-17~). priceSrc = 'erp'.
  이미 값이 있으면 ERP 판매가와 달라도 건드리지 않는다. 채운 목록도 /api/margin-sync 에 남겨 팝업에 보인다.
- 저장 전 마진테이블 전체를 daily-sales/margin_backup/ 에 백업한다.
"""
import collections
import datetime
import json
import re
import sys
import urllib.error
import urllib.request
from pathlib import Path

import openpyxl

BASE = 'https://coupang-po.pages.dev'
UA = {'User-Agent': 'Mozilla/5.0 daily-sales/1.0', 'Content-Type': 'application/json'}
PO_ROOT = Path(__file__).resolve().parent.parent
BACKUP_DIR = PO_ROOT / 'daily-sales' / 'margin_backup'
MIN_ERP_ROWS = 3000          # 제품유형 '전체'면 7천 행 이상. 이보다 적으면 잘못 받은 파일
MAX_CHANGE_RATIO = 0.5       # 비교한 상품의 절반 넘게 바뀌면 이상한 파일로 보고 중단


def key(s):
    return re.sub(r'\s+', '', str(s or '')).lower()


def num(v):
    if v is None or v == '':
        return None
    try:
        return float(str(v).replace(',', '').strip())
    except ValueError:
        return None


def today_kst():
    return (datetime.datetime.now(datetime.timezone.utc) + datetime.timedelta(hours=9)).date().isoformat()


def http(method, path, body=None):
    data = json.dumps(body, ensure_ascii=False).encode('utf-8') if body is not None else None
    req = urllib.request.Request(BASE + path, data=data, method=method, headers=UA)
    with urllib.request.urlopen(req, timeout=30) as r:
        return r.read().decode('utf-8')


def read_erp(path):
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).active
    rows = ws.iter_rows(values_only=True)
    header = [str(h).strip() if h is not None else '' for h in next(rows)]
    for need in ('제품명', '원가'):
        if need not in header:
            raise SystemExit(f'ERP 엑셀에 {need} 열이 없음: {header}')
    ni, ci = header.index('제품명'), header.index('원가')
    pi = header.index('상품코드') if '상품코드' in header else None
    mi = header.index('모델명') if '모델명' in header else None
    si = header.index('판매가') if '판매가' in header else None
    txt = lambda r, i: str(r[i]).strip() if i is not None and r[i] not in (None, '') else ''
    erp = collections.defaultdict(lambda: {'cost': set(), 'code': set(), 'model': set(), 'price': set()})
    n = 0
    for r in rows:
        if not r or r[ni] in (None, ''):
            continue
        n += 1
        c = num(r[ci])
        e = erp[key(r[ni])]
        e['cost'].add(round(c) if c is not None else None)
        e['code'].add(txt(r, pi))
        e['model'].add(txt(r, mi))
        sp = num(r[si]) if si is not None else None
        e['price'].add(round(sp) if sp is not None and sp > 0 else None)
    if n < MIN_ERP_ROWS:
        raise SystemExit(f'ERP 엑셀 행이 {n}개뿐 — 제품유형이 전체가 아닌 파일로 보여 중단')
    return erp, n


def plan(state, erp, today):
    """바뀔 행을 state 에 직접 반영하고 (원가 변경 목록, 비교 수, 프로코드/모델명 변경 수, 소비자가 채운 목록)을 돌려준다."""
    changes, compared, code_changes, price_fills = [], 0, 0, []
    for row in state.get('rows', []):
        e = erp.get(key(row.get('name')))
        if not e:
            continue
        # 소비자가 빈칸만 ERP 판매가로 (같은 제품명에 판매가가 하나뿐일 때)
        if num(row.get('price')) in (None, 0) and len(e['price']) == 1 and next(iter(e['price'])):
            row['price'] = next(iter(e['price']))
            row['priceSrc'] = 'erp'
            price_fills.append({'sku': str(row.get('sku') or ''), 'name': row.get('name') or '', 'after': row['price']})
        for fld, src in (('procode', 'code'), ('model', 'model')):
            vals = e[src]
            if len(vals) == 1 and next(iter(vals)) and str(row.get(fld) or '').strip() != next(iter(vals)):
                row[fld] = next(iter(vals))
                code_changes += 1
        hit = e['cost']
        if len(hit) != 1:
            continue
        ec = next(iter(hit))
        if not ec or ec <= 0:
            continue
        compared += 1
        before = num(row.get('originN'))
        if before is not None and round(before) == ec:
            continue
        if before is not None and row.get('originNDate') != today:
            row['origin'] = row.get('originN')
            if row.get('originNDate'):
                row['originDate'] = row['originNDate']
            else:
                row.pop('originDate', None)
        row['originN'] = ec
        row['originNDate'] = today
        row['originNSrc'] = 'erp'
        changes.append({'sku': str(row.get('sku') or ''), 'name': row.get('name') or '',
                        'before': round(before) if before is not None else None, 'after': ec})
    return changes, compared, code_changes, price_fills


def main():
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    dry = '--dry-run' in sys.argv
    if not args:
        raise SystemExit('사용: python scripts/sync_erp_cost.py <제품 현황 조회.xlsx> [--dry-run]')
    xlsx = Path(args[0])
    today = today_kst()
    erp, n_erp = read_erp(xlsx)
    print(f'ERP 제품 현황: {n_erp}행, 제품명 {len(erp)}개 ({xlsx.name})')

    for attempt in range(3):
        raw = http('GET', '/api/margin-state')
        state = json.loads(raw)
        if not isinstance(state, dict) or not isinstance(state.get('rows'), list) or len(state['rows']) < 100:
            raise SystemExit('마진테이블을 읽지 못함 — 중단')
        changes, compared, code_changes, price_fills = plan(state, erp, today)
        print(f'마진테이블 {len(state["rows"])}행 중 ERP와 비교 {compared}개, 원가 다름 {len(changes)}개, '
              f'프로코드·모델명 채움/변경 {code_changes}칸, 빈 소비자가 채움 {len(price_fills)}개')
        if not changes and not code_changes and not price_fills:
            return 0
        if len(changes) > compared * MAX_CHANGE_RATIO:
            raise SystemExit(f'비교 {compared}개 중 {len(changes)}개가 바뀜 — 비정상으로 보고 저장 안 함')
        for c in changes:
            print(f"  {c['sku']:>10} {c['name']}: {c['before']} → {c['after']}")
        for c in price_fills:
            print(f"  {c['sku']:>10} {c['name']}: 소비자가 빈칸 → {c['after']}")
        if dry:
            print('(dry-run: 저장 안 함)')
            return 0
        # 저장 직전 다시 읽어 그사이 누가 저장했으면 처음부터 다시
        if http('GET', '/api/margin-state') != raw:
            print('그사이 마진테이블이 저장됨 → 다시 비교')
            continue
        BACKUP_DIR.mkdir(parents=True, exist_ok=True)
        stamp = datetime.datetime.now().strftime('%Y-%m-%d_%H%M%S')
        (BACKUP_DIR / f'margin_state_{stamp}.json').write_text(raw, encoding='utf-8')
        payload = dict(state)
        payload['client'] = 'erp-sync'
        payload['baseRev'] = state.get('rev')  # 서버는 읽은 버전 그대로일 때만 저장 (그사이 저장되면 409)
        try:
            http('POST', '/api/margin-state', payload)
        except urllib.error.HTTPError as e:
            if e.code == 409:
                print('그사이 마진테이블이 저장됨(409) → 다시 비교')
                continue
            raise
        after = {(str(r.get('sku') or ''), r.get('name') or ''): r
                 for r in json.loads(http('GET', '/api/margin-state')).get('rows', [])}
        ok = sum(1 for c in changes if num((after.get((c['sku'], c['name'])) or {}).get('originN')) == c['after'])
        okp = sum(1 for c in price_fills if num((after.get((c['sku'], c['name'])) or {}).get('price')) == c['after'])
        print(f'저장 완료: 원가 {ok}/{len(changes)}개, 소비자가 {okp}/{len(price_fills)}개 반영 확인, '
              f'프로코드·모델명 {code_changes}칸 (백업 margin_state_{stamp}.json)')
        if changes or price_fills:
            http('POST', '/api/margin-sync', {'date': today, 'file': xlsx.name, 'compared': compared,
                                               'changes': changes, 'priceFills': price_fills})
        return 0 if ok == len(changes) and okp == len(price_fills) else 1
    raise SystemExit('마진테이블이 계속 바뀌어 저장 못 함 — 다음 실행에서 다시 시도')


if __name__ == '__main__':
    sys.exit(main())
