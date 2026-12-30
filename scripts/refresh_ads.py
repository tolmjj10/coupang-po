"""
쿠팡 매출 성장 광고 보고서 → data/ads/ (허브 '광고' 탭 원본)

  python scripts/refresh_ads.py            # 마지막 저장일 다음날~어제 수집 → 변환 → push (평일 1일치, 월요일 금~일 3일치)
  python scripts/refresh_ads.py --from 2026-12-01 --to 2026-12-28   # 기간 지정 수집
  python scripts/refresh_ads.py --build    # 이미 받은 result.json 파일로 변환만
  python scripts/refresh_ads.py --bids     # 설정 입찰가만 다시 조회
  옵션: --no-push, --kw-only (키워드 보고서만 다시 수집)

- 광고센터에서는 캠페인 전체로 받고, 여기서 오아/보아르만 남긴다. 다른 브랜드는 저장하지 않고 합계만 로그에 찍는다.
- 전환은 1일 기준과 14일 기준을 모두 저장. 광고비는 VAT 별도.
- data/ads/<YYYY-MM>.json     날짜별 [캠페인, 옵션ID, 지면, 노출, 클릭, 광고비, 주문1일, 매출1일, 주문14일, 매출14일, 판매수량1일, 판매수량14일]
- data/ads/kw/<YYYY-MM-DD>.json  하루치 [캠페인, 키워드, 노출, 클릭, 광고비, 주문1일, 매출1일, 주문14일, 매출14일, 판매수량1일, 판매수량14일] (검색 영역)
  클릭·주문이 있는 키워드 전부 + 클릭 없는 키워드는 하루 노출 KW_MIN_IMP 이상만. 원본(하루 60MB)은 변환 후 삭제
- data/ads/bids.json  광고센터에 설정된 입찰가 {캠페인: {ai:AI 광고 1/수동 0, b:일예산, on:켜짐, s:검색, n:비검색, roas:목표 광고수익률, kw:{키워드:[원]}, neg:[제외 키워드]}} — 하루 1회
"""
import argparse, datetime as dt, json, re, subprocess, sys, urllib.request, warnings
from pathlib import Path
import pandas as pd
warnings.filterwarnings('ignore')
try:
    sys.stdout.reconfigure(encoding='utf-8')
except Exception:
    pass

ROOT = Path(__file__).resolve().parent.parent
WORK = ROOT / 'settlement_files' / 'ads'      # gitignore 대상 (원본 엑셀은 올리지 않음)
OUT = ROOT / 'data' / 'ads'
FETCH = ROOT / 'scripts' / 'fetch_ads.mjs'
FETCH_BIDS = ROOT / 'scripts' / 'fetch_ad_bids.mjs'
KW_MIN_IMP = 20                               # 클릭 없는 키워드 저장 기준 (캠페인·키워드별 하루 노출)
MAX_DAYS = 31                                 # 광고센터 최장 한 달

# settlement.html EXCLUDED_BRAND_KEYWORDS 와 같게 유지
EXCLUDED = ['뉴트리', '삼대오백', '매시브', '엠엑시브', 'mxssive', '바이퍼', '온살', '루메어카이브', '루메아카이브']
AREA = {'검색 영역': 0, '비검색 영역': 1}       # 그 밖(오디언스 플러스 등 외부 채널) = 2
NUM = {'imp': '노출수', 'clk': '클릭수', 'cost': '광고비', 'o1': '총 주문수(1일)', 'r1': '총 전환매출액(1일)',
       'o14': '총 주문수(14일)', 'r14': '총 전환매출액(14일)', 'q1': '총 판매수량(1일)', 'q14': '총 판매수량(14일)'}

COLS_USED = {'날짜', '캠페인 ID', '캠페인명', '광고집행 상품명', '광고집행 옵션ID', '광고 노출 지면', '키워드', *NUM.values()}


def brand_of(camp, prod):
    """오아/보아르면 브랜드명, 아니면 ''. 캠페인명 우선, 없으면 상품명 앞머리."""
    text = f'{camp} {prod}'.lower()
    if any(k in text for k in EXCLUDED):
        return ''
    if '보아르' in camp:
        return '보아르'
    if '오아' in camp:
        return '오아'
    p = re.sub(r'^\[(오아|보아르)\]', r'\1', prod.strip())
    return '보아르' if p.startswith('보아르') else '오아' if p.startswith('오아') else ''


def read_report(path):
    p = Path(path)
    use = lambda c: c in COLS_USED
    if p.suffix.lower() == '.xlsx':
        d = pd.read_excel(p, dtype=str, keep_default_na=False, usecols=use)
    else:                                     # 10만 행 초과면 탭 구분 텍스트로 내려옴
        d = pd.read_csv(p, sep='\t', dtype=str, keep_default_na=False, encoding='utf-8-sig', usecols=use)
    miss = [c for c in COLS_USED - {'키워드'} if c not in d.columns]
    if miss:
        raise SystemExit(f'[err] {p.name}: 열 없음 {miss}')
    for k, c in NUM.items():
        d[k] = pd.to_numeric(d[c].str.replace(',', ''), errors='coerce').fillna(0)
    clean = lambda s: s.str.replace(r'\.0$', '', regex=True).str.strip()
    x = clean(d['날짜'])
    d['day'] = x.str[:4] + '-' + x.str[4:6] + '-' + x.str[6:8]
    d['cid'], d['opt'] = clean(d['캠페인 ID']), clean(d['광고집행 옵션ID'])
    d['cname'], d['prod'] = d['캠페인명'].str.strip(), d['광고집행 상품명'].str.strip()
    d['area'] = d['광고 노출 지면'].map(AREA).fillna(2).astype(int)
    d = d[d['cid'] != '']
    pairs = d[['cname', 'prod']].drop_duplicates()
    bm = {(a, b): brand_of(a, b) for a, b in pairs.itertuples(index=False)}
    d['brand'] = [bm[k] for k in zip(d['cname'], d['prod'])]
    return d


def load_month(name):
    p = OUT / name
    return json.loads(p.read_text(encoding='utf-8')) if p.exists() else {}


def dump(name, obj):
    tmp = OUT / (name + '.tmp')
    tmp.parent.mkdir(parents=True, exist_ok=True)
    tmp.write_text(json.dumps(obj, ensure_ascii=False, separators=(',', ':')), encoding='utf-8')
    tmp.replace(OUT / name)


def margin_map():
    """옵션ID → [SKU, 카테고리, 담당자, 전산 상품명] (마진테이블 KV). 실패하면 기존 값 유지."""
    try:
        r = urllib.request.Request('https://coupang-po.pages.dev/api/margin-state', headers={'User-Agent': 'Mozilla/5.0'})
        rows = json.load(urllib.request.urlopen(r, timeout=30))['rows']
        return {str(x['viid']).strip(): [str(x.get('sku') or ''), x.get('cat') or '', x.get('owner') or '', x.get('name') or '']
                for x in rows if x.get('viid')}
    except Exception as e:
        print('[warn] 마진테이블 매핑 실패 — 기존 매핑 유지:', e)
        return {}


def build_kw(res):
    """키워드 보고서를 하루씩 변환 (메모리 절약). 변환이 끝난 원본은 지운다."""
    for p in map(Path, res['files']['keyword']):
        if not p.exists():
            continue
        kw = read_report(p)
        if '키워드' not in kw.columns:
            raise SystemExit('[err] 키워드 보고서에 키워드 열 없음')
        kw = kw[(kw['brand'] != '') & (kw['area'] == 0)]
        kw = kw.assign(word=kw['키워드'].str.strip())
        kw = kw[~kw['word'].isin(['', '-'])]
        for d, x in kw.groupby('day'):
            w = x.groupby(['cid', 'word'], sort=True)[list(NUM)].sum()
            hit = (w['clk'] > 0) | (w['o14'] > 0)
            w = w[hit | (w['imp'] >= KW_MIN_IMP)]
            dump(f'kw/{d}.json', [[k[0], k[1], *(int(round(v)) for v in t)] for k, t in zip(w.index, w.values)])
            print(f'[키워드] {d} 클릭·주문 {int(hit.sum()):,}개 + 클릭 없음(노출 {KW_MIN_IMP}↑) {len(w) - int(hit.sum()):,}개', flush=True)
        p.unlink()
    days = pd.date_range(res['from'], res['to']).strftime('%Y-%m-%d')
    miss = [d for d in days if not (OUT / 'kw' / f'{d}.json').exists()]
    if miss:
        raise SystemExit(f'[err] 키워드 데이터가 없는 날짜 {miss}')


def build(res):
    days = pd.date_range(res['from'], res['to']).strftime('%Y-%m-%d').tolist()
    item = pd.concat([read_report(p) for p in res['files']['vendorItem']], ignore_index=True)
    got = item.groupby('day')['cost'].sum()
    empty = [d for d in days if got.get(d, 0) <= 0]
    if empty:
        raise SystemExit(f'[err] 광고비가 없는 날짜 {empty} — 아직 집계 전으로 보고 저장하지 않음')
    build_kw(res)
    out = item[item['brand'] == '']
    if len(out):
        g = out[out['cost'] > 0].groupby('cname')['cost'].sum().sort_values(ascending=False)
        print(f"[제외] 다른 브랜드 캠페인 {len(g)}개 광고비 {int(out['cost'].sum()):,}원")
        odd = [c for c in g.index if not any(k in c.lower() for k in EXCLUDED)]
        if odd:
            print('[제외-확인] 제외 키워드에 없는 캠페인:', odd[:20])
    item = item[item['brand'] != '']
    mm, cols = margin_map(), list(NUM)
    ints = lambda t: [int(round(v)) for v in t]
    for ym in sorted({d[:7] for d in days}):
        mdays = [d for d in days if d[:7] == ym]
        a = load_month(f'{ym}.json') or {'camps': {}, 'items': {}, 'days': {}}
        for d in mdays:
            x = item[item['day'] == d]
            g = x.groupby(['cid', 'opt', 'area'], sort=True)[cols].sum()
            g = g[(g != 0).any(axis=1)]
            a['days'][d] = [[k[0], k[1], int(k[2]), *ints(v)] for k, v in zip(g.index, g.values)]
            for c, n, br in x[['cid', 'cname', 'brand']].drop_duplicates('cid').itertuples(index=False):
                a['camps'][c] = [n, br]
            for o, p in x[['opt', 'prod']].drop_duplicates('opt').itertuples(index=False):
                a['items'][o] = [p, *(mm.get(o) or (a['items'].get(o) or [''] * 5)[1:5])]
        for o in a['items']:                  # 마진테이블이 나중에 채워진 상품도 반영
            if o in mm:
                a['items'][o][1:5] = mm[o]
        used = {r[0] for v in a['days'].values() for r in v}
        useo = {r[1] for v in a['days'].values() for r in v}
        a['camps'] = {k: v for k, v in sorted(a['camps'].items()) if k in used}
        a['items'] = {k: v for k, v in sorted(a['items'].items()) if k in useo}
        a['days'] = dict(sorted(a['days'].items()))
        dump(f'{ym}.json', a)
        t = [r for d in mdays for r in a['days'][d]]
        print(f"[{ym}] {mdays[0]}~{mdays[-1]} 오아/보아르 광고비 {sum(r[5] for r in t):,} · 매출(1일) {sum(r[7] for r in t):,} · 매출(14일) {sum(r[9] for r in t):,}")
    all_days = sorted(d for p in OUT.glob('20??-??.json') for d in json.loads(p.read_text(encoding='utf-8'))['days'])
    dump('index.json', {'days': all_days, 'updated': dt.datetime.now().isoformat(timespec='minutes')})


def refresh_bids(force=False):
    """설정 입찰가 조회. 오늘 이미 받았으면 건너뛴다. 실패해도 광고 데이터에는 영향 없음 → True 면 새로 저장됨"""
    today = dt.date.today().isoformat()
    if not force and (load_month('bids.json').get('updated') or '')[:10] == today:
        return False
    try:
        days = [d for d in load_month('index.json').get('days', [])][-30:]
        camps = sorted({r[0] for ym in {d[:7] for d in days} for d, rows in load_month(f'{ym}.json')['days'].items() if d in days for r in rows})
        WORK.mkdir(parents=True, exist_ok=True)
        (WORK / 'bids_params.json').write_text(json.dumps({'camps': camps}), encoding='utf-8')
        raw = WORK / 'bids_raw.json'
        raw.unlink(missing_ok=True)
        r = subprocess.run(f'ego-browser nodejs -e "await import(\'file:///{FETCH_BIDS.as_posix()}\')"', shell=True, timeout=900)
        if r.returncode or not raw.exists():
            raise RuntimeError(f'조회 실패 (code={r.returncode})')
        res = json.loads(raw.read_text(encoding='utf-8'))
        if res['fail']:
            print('[입찰가] 실패:', res['fail'][:5])
        if len(res['camps']) < len(camps) * 0.8:
            raise RuntimeError(f"{len(res['camps'])}/{len(camps)}개만 조회됨 — 기존 값 유지")
        dump('bids.json', {'updated': dt.datetime.now().isoformat(timespec='minutes'), 'camps': dict(sorted(res['camps'].items()))})
        return True
    except Exception as e:
        print('[warn] 설정 입찰가 조회 실패 — 기존 값 유지, 다음 예약 시각에 다시 시도:', e)
        return False


def git_push(msg):
    git = lambda *a, **k: subprocess.run(['git', *a], cwd=ROOT, **k)
    git('add', 'data/ads', check=True)
    if git('diff', '--cached', '--quiet', '--', 'data/ads').returncode == 0:
        print('[git] 변경 없음')
    else:
        git('commit', '-m', msg, '--', 'data/ads', check=True)   # 다른 작업이 스테이징한 파일은 건드리지 않음
    for _ in range(3):
        if git('push').returncode == 0:
            print('[git] push 완료')
            return
        git('pull', '--rebase', '--autostash')
    raise SystemExit('[err] git push 실패')


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--from', dest='frm'); ap.add_argument('--to')
    ap.add_argument('--build', action='store_true'); ap.add_argument('--no-push', action='store_true')
    ap.add_argument('--kw-only', action='store_true')
    ap.add_argument('--bids', action='store_true')
    a = ap.parse_args()
    if a.bids:
        if not refresh_bids(force=True):
            raise SystemExit(1)
        if not a.no_push:
            git_push('광고 설정 입찰가 갱신')
        return
    if not a.build:
        yday = dt.date.today() - dt.timedelta(days=1)
        to = dt.date.fromisoformat(a.to) if a.to else yday
        if a.frm:
            frm = dt.date.fromisoformat(a.frm)
        else:
            idx = load_month('index.json').get('days') or []
            frm = dt.date.fromisoformat(idx[-1]) + dt.timedelta(days=1) if idx else to
        if frm > to:
            print(f'[skip] {to} 까지 이미 저장됨')
            if refresh_bids() and not a.no_push:
                git_push('광고 설정 입찰가 갱신')
            return
        frm = max(frm, to - dt.timedelta(days=MAX_DAYS - 1))
        WORK.joinpath('raw').mkdir(parents=True, exist_ok=True)
        (WORK / 'params.json').write_text(json.dumps(
            {'from': str(frm), 'to': str(to), 'dest': (WORK / 'raw').as_posix(),
             'reports': ['keyword'] if a.kw_only else ['vendorItem', 'keyword']}), encoding='utf-8')
        (WORK / 'result.json').unlink(missing_ok=True)
        print(f'[수집] {frm} ~ {to}', flush=True)
        r = subprocess.run(f'ego-browser nodejs -e "await import(\'file:///{FETCH.as_posix()}\')"', shell=True)
        if r.returncode or not (WORK / 'result.json').exists():
            raise SystemExit(f'[err] 광고 보고서 수집 실패 (code={r.returncode}) — 다음 예약 시각에 다시 시도')
    res = json.loads((WORK / 'result.json').read_text(encoding='utf-8'))
    build_kw(res) if a.kw_only else build(res)
    if not a.no_push:
        git_push(f"광고 데이터 자동 갱신 ({res['to']})")   # 입찰가 조회가 늦어져도 광고 데이터는 먼저 올린다
        if refresh_bids():
            git_push('광고 설정 입찰가 갱신')


if __name__ == '__main__':
    main()
