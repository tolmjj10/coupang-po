"""
쿠팡 입고상세내역(정산 > 일반매입계정 > 입고상세내역 다운로드, Coupang_Stocked_Data_List_*.xlsx)
→ data/stocked/<YYYY-MM>.json  (발주 탭 입고액 패널의 실입고 금액 원본)

- 금액은 엑셀의 '총공급가액'(VAT 제외) 그대로. 반출 행은 빼기.
- 브랜드: 오아/보아르만 (정산 탭과 같은 제외 키워드). 그 밖의 브랜드는 excluded 에 합계만 남김.
- 가전디지털: settlement/ce_skus.json 의 SKU.

입력 폴더 (같은 달은 끝 날짜가 가장 늦은 파일 하나만 사용):
  settlement_files/stocked/  ← scripts/fetch_stocked.mjs 가 매일 받는 당월(+월초엔 전월) 파일
  settlement_files/3/        ← 정산 파일3 (지난 달 확정본)
실행:
  python scripts/build_stocked.py          # 변환만
  python scripts/build_stocked.py --push   # 변환 후 data/stocked/ 커밋·push
"""
import json, re, os, sys, subprocess, datetime as dt
from pathlib import Path
try:
    sys.stdout.reconfigure(encoding='utf-8')
except Exception:
    pass
import warnings
warnings.filterwarnings('ignore')
import openpyxl

ROOT = Path(__file__).resolve().parent.parent
SRC_DIRS = [ROOT / 'settlement_files' / '3', ROOT / 'settlement_files' / 'stocked']
OUT_DIR = ROOT / 'data' / 'stocked'
CE_PATH = ROOT / 'settlement' / 'ce_skus.json'

# settlement.html EXCLUDED_BRAND_KEYWORDS 와 같게 유지
EXCLUDED = ['뉴트리', '삼대오백', '매시브', '엠엑시브', 'mxssive', '바이퍼', '온살', '루메어카이브', '루메아카이브']
FNAME = re.compile(r'Coupang_Stocked_Data_List\((\d{4})-(\d{2})-(\d{2})~(\d{4})-(\d{2})-(\d{2})\)\.xlsx$', re.I)


def brand_of(name):
    """오아/보아르면 브랜드명, 아니면 ''. po.html inbBrandOf 와 같은 규칙."""
    s = str(name or '').strip()
    low = s.lower()
    if any(k in low for k in EXCLUDED):
        return ''
    if low.startswith('box_'):
        s = s[4:].strip()
    s = re.sub(r'^\[(오아|보아르)\]\s*', r'\1 ', s)
    if s.startswith('보아르'):
        return '보아르'
    if s.startswith('오아'):
        return '오아'
    return ''


def other_label(name):
    s = str(name or '').strip()
    if s.lower().startswith('box_'):
        s = s[4:]
    return (s.split(' ')[0] or '기타')[:20]


def num(v):
    try:
        return float(str(v).replace(',', '').strip() or 0)
    except Exception:
        return 0.0


def pick_files():
    """월별로 범위가 가장 긴(끝 날짜가 가장 늦은) 파일 하나. 같은 끝 날짜면 stocked 폴더(나중 순서) 우선."""
    best = {}
    for d in SRC_DIRS:
        if not d.is_dir():
            continue
        for p in sorted(d.glob('*.xlsx')):
            m = FNAME.search(p.name)
            if not m:
                continue
            y1, m1, d1, y2, m2, d2 = m.groups()
            if (y1, m1) != (y2, m2) or d1 != '01':
                continue
            ym = f'{y1}-{m1}'
            end = f'{y2}-{m2}-{d2}'
            if ym not in best or end >= best[ym][0]:
                best[ym] = (end, p)
    return best


def read_rows(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.worksheets[0]
    it = ws.iter_rows(values_only=True)
    head = [str(h or '').strip() for h in next(it)]
    ix = {h: i for i, h in enumerate(head)}
    need = ['구분', 'SKU번호', 'SKU명', '입고/반출시각', '수량', '총공급가액']
    miss = [k for k in need if k not in ix]
    if miss:
        raise SystemExit(f'[err] {path.name}: 열 없음 {miss} / 실제 {head}')
    for r in it:
        if not r or not r[ix['구분']]:
            continue
        yield {k: r[ix[k]] for k in need}


def build_month(ym, end, path, ce):
    days, excluded = {}, {}
    rows = 0
    for r in read_rows(path):
        rows += 1
        when = str(r['입고/반출시각'] or '').strip().replace('/', '-')[:10]
        if not re.match(r'\d{4}-\d{2}-\d{2}$', when) or when[:7] != ym:
            continue
        sign = 1 if str(r['구분']).strip() == '발주' else -1   # 반출 = 빼기
        sku = str(r['SKU번호'] or '').strip()
        name = str(r['SKU명'] or '').strip()
        qty = int(num(r['수량'])) * sign
        amt = int(round(num(r['총공급가액']))) * sign
        if not brand_of(name):
            k = other_label(name)
            excluded[k] = excluded.get(k, 0) + amt
            continue
        is_ce = 1 if sku in ce else 0
        day = days.setdefault(when, {'all': 0, 'ce': 0, 'qty': 0, 'items': {}})
        day['all'] += amt
        day['qty'] += qty
        if is_ce:
            day['ce'] += amt
        it = day['items'].setdefault(sku, [sku, name, 0, 0, is_ce])
        it[2] += qty
        it[3] += amt
    out_days = {}
    for d in sorted(days):
        x = days[d]
        items = sorted(x['items'].values(), key=lambda v: -v[3])
        out_days[d] = {'all': x['all'], 'ce': x['ce'], 'qty': x['qty'], 'items': items}
    return {
        'ym': ym,
        'source': f'쿠팡 입고상세내역 {path.name}',
        'range_end': end,
        'through': max(out_days) if out_days else '',
        'built_at': dt.datetime.now().isoformat(timespec='seconds'),
        'brands': ['오아', '보아르'],
        'rows': rows,
        'total': {'all': sum(v['all'] for v in out_days.values()), 'ce': sum(v['ce'] for v in out_days.values())},
        'excluded': dict(sorted(excluded.items(), key=lambda kv: -kv[1])),
        'days': out_days,
    }


def write_if_changed(path, obj):
    """built_at 만 다르면 쓰지 않는다 (불필요한 커밋 방지)."""
    if path.exists():
        try:
            old = json.loads(path.read_text(encoding='utf-8'))
            a = dict(old); b = dict(obj)
            a.pop('built_at', None); b.pop('built_at', None)
            if a == b:
                return False
        except Exception:
            pass
    path.write_text(json.dumps(obj, ensure_ascii=False, separators=(',', ':')), encoding='utf-8')
    return True


def update_index():
    months = sorted(p.stem for p in OUT_DIR.glob('20??-??.json'))
    info = {}
    for m in months:
        j = json.loads((OUT_DIR / f'{m}.json').read_text(encoding='utf-8'))
        info[m] = j.get('through', '')
    idx = {'months': months, 'through': info}
    p = OUT_DIR / 'index.json'
    old = p.read_text(encoding='utf-8') if p.exists() else ''
    new = json.dumps(idx, ensure_ascii=False, separators=(',', ':'))
    if old != new:
        p.write_text(new, encoding='utf-8')


def git_push():
    os.chdir(ROOT)
    subprocess.run(['git', 'add', 'data/stocked/'], check=True)
    if subprocess.run(['git', 'diff', '--cached', '--quiet']).returncode == 0:
        print('[git] 변경 없음 — push 생략')
        return
    msg = f'입고상세 자동 갱신 ({dt.date.today().isoformat()})'
    subprocess.run(['git', 'commit', '-m', msg], check=True)
    stash = subprocess.run(['git', 'stash', '-u'], capture_output=True, text=True, encoding='utf-8', errors='replace')
    stashed = 'No local changes' not in (stash.stdout or '')
    try:
        subprocess.run(['git', 'pull', '--rebase'], check=False)
        subprocess.run(['git', 'push'], check=True)
    finally:
        if stashed:
            subprocess.run(['git', 'stash', 'pop'], check=False)
    print(f'[git] push 완료: {msg}')


def main():
    ce_raw = json.loads(CE_PATH.read_text(encoding='utf-8'))
    ce = set(map(str, ce_raw if isinstance(ce_raw, list) else ce_raw.get('skus', [])))
    files = pick_files()
    if not files:
        raise SystemExit('[err] 입고상세 엑셀 없음')
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    for ym in sorted(files):
        end, path = files[ym]
        obj = build_month(ym, end, path, ce)
        changed = write_if_changed(OUT_DIR / f'{ym}.json', obj)
        t = obj['total']
        print(f"[{ym}] {path.parent.name}/{path.name}  ~{obj['through']}  오아/보아르 {t['all']:,}  가전디지털 {t['ce']:,}"
              f"  제외 {sum(obj['excluded'].values()):,}  {'갱신' if changed else '변경 없음'}")
    update_index()
    # 같은 달의 옛 다운로드 파일 정리 (가장 최근 것만 남김)
    sd = ROOT / 'settlement_files' / 'stocked'
    if sd.is_dir():
        keep = {p for _, p in files.values()}
        for p in sd.glob('*.xlsx'):
            m = FNAME.search(p.name)
            if m and p not in keep and f'{m.group(1)}-{m.group(2)}' in files:
                p.unlink()
    if '--push' in sys.argv:
        git_push()


if __name__ == '__main__':
    main()
