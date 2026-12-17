"""이슈제품.xlsx 왼쪽 목록(A~C열) 정렬.

순서: 입고X(재고X 포함) → 협의 → 광고OFF → 기타 메모 → 단종예정 → 단종
- 같은 묶음 안에서는 원래 순서를 지킨다 → 누가 맨 밑에 추가한 행은 그 묶음의 맨 끝으로 간다.
- 메모(특이사항)가 빈 행과 통째로 빈 줄은 뺀다 (입고완료로 메모만 지워진 행 등).
- 메모가 '단종'인데 SKU가 마진테이블(/api/margin-state)에 아예 없으면 뺀다 (2026-12-17 사용자 요청).
  마진테이블을 못 읽으면 이 정리는 건너뛴다. '단종예정'은 대상 아님.
- 오른쪽 카테고리 표(H~K열)와 머리글(1행)은 건드리지 않는다.

GitHub의 최신 파일(origin/main)을 읽어 정렬하고, 바뀌었을 때만 커밋해서 push 한다.
작업 폴더(working tree)는 건드리지 않으므로 다른 파일을 고치는 중이어도 안전하다.
push 뒤 로컬 main 은 fast-forward 가 될 때만 따라간다.

  python scripts/sort_issue_products.py            # 정렬 후 push
  python scripts/sort_issue_products.py --dry-run  # 결과만 출력
  python scripts/sort_issue_products.py --file 경로.xlsx  # 로컬 파일을 정렬해 같은 자리에 저장 (테스트용)

매일 아침 run_daily.py 3.92단계(입고완료 메모 삭제 다음, 일일판매량 빌드 전)에서 실행한다.
"""
import io
import json
import os
import re
import subprocess
import sys
import tempfile
import urllib.request
from pathlib import Path

import openpyxl

try:
    sys.stdout.reconfigure(encoding='utf-8')
except Exception:
    pass

REPO = Path(os.environ.get('REPO_DIR', Path(__file__).resolve().parent.parent))
PATH_IN_REPO = 'data/이슈제품.xlsx'
BRANCH = 'main'
COLS = 3  # A SkuID, B SKU명, C 특이사항

GROUPS = ['입고X', '협의', '광고OFF', '기타', '단종예정', '단종']
MARGIN_API = 'https://coupang-po.pages.dev/api/margin-state'


def margin_skus():
    """마진테이블에 있는 SKU# 집합. 못 읽거나 이상하면 None (→ 단종 정리 건너뜀)."""
    try:
        req = urllib.request.Request(MARGIN_API, headers={'User-Agent': 'Mozilla/5.0 daily-sales/1.0'})
        rows = json.loads(urllib.request.urlopen(req, timeout=30).read()).get('rows', [])
        skus = {str(r.get('sku') or '').strip() for r in rows if str(r.get('sku') or '').strip()}
        if len(rows) < 100:
            print(f'마진테이블 {len(rows)}행뿐 — 단종 정리 건너뜀')
            return None
        return skus
    except Exception as e:
        print(f'마진테이블 읽기 실패 — 단종 정리 건너뜀: {e}')
        return None


def group_of(memo):
    t = re.sub(r'\s+', '', str(memo or '')).upper()
    if t.startswith('입고X') or t.startswith('재고X'):
        return 0
    if t.startswith('협의'):
        return 1
    if t.startswith('광고OFF'):
        return 2
    if t.startswith('단종예정'):
        return 4
    if t.startswith('단종'):
        return 5
    return 3


def sort_sheet(ws, keep_skus=None):
    """정렬해서 ws 에 바로 쓴다. (바뀌었는지, 묶음별 개수, 뺀 행 목록)을 돌려준다.
    keep_skus: 마진테이블 SKU 집합. 주면 '단종'인데 여기 없는 행을 뺀다."""
    last = 1
    for r in range(2, ws.max_row + 1):
        if any(ws.cell(r, c).value not in (None, '') for c in range(1, COLS + 1)):
            last = r
    entries, removed = [], []
    for r in range(2, last + 1):
        cells = [ws.cell(r, c) for c in range(1, COLS + 1)]
        vals = [c.value for c in cells]
        if all(v in (None, '') for v in vals):
            removed.append((r, None, None, '(빈 줄)'))
            continue
        if vals[2] in (None, '') or not str(vals[2]).strip():
            removed.append((r, vals[0], vals[1], '(메모 없음)'))
            continue
        entries.append({'row': r, 'vals': vals, 'styles': [c._style for c in cells], 'g': group_of(vals[2])})
    # 같은 SKU가 두 번 있으면 아래쪽(나중에 추가한) 행만 남긴다 — 일일판매량·발주리스트도 아래쪽 메모를 쓴다.
    # 정렬로 순서가 바뀌면 옛 메모가 이기게 되므로 미리 정리.
    last_of = {}
    for e in entries:
        s = str(e['vals'][0]).strip() if e['vals'][0] not in (None, '') else ''
        if s:
            last_of[s] = e['row']
    dup = [e for e in entries if e['vals'][0] not in (None, '') and last_of[str(e['vals'][0]).strip()] != e['row']]
    for e in dup:
        removed.append((e['row'], e['vals'][0], e['vals'][1], f"(같은 SKU 아래 행이 최신 — 옛 메모 '{e['vals'][2]}')"))
    entries = [e for e in entries if e not in dup]
    if keep_skus is not None:
        gone = [e for e in entries if e['g'] == 5 and e['vals'][0] not in (None, '')
                and str(e['vals'][0]).strip() not in keep_skus]
        for e in gone:
            removed.append((e['row'], e['vals'][0], e['vals'][1], '(단종 + 마진테이블에 없음)'))
        entries = [e for e in entries if e not in gone]
    ordered = sorted(entries, key=lambda e: e['g'])  # sorted 는 안정 정렬 → 묶음 안 원래 순서 유지
    changed = bool(removed) or [e['row'] for e in ordered] != [e['row'] for e in entries]
    counts = {name: sum(1 for e in entries if e['g'] == i) for i, name in enumerate(GROUPS)}
    if not changed:
        return False, counts, removed
    for i, e in enumerate(ordered):
        r = 2 + i
        for c in range(COLS):
            cell = ws.cell(r, c + 1)
            cell.value = e['vals'][c]
            cell._style = e['styles'][c]
    for r in range(2 + len(ordered), last + 1):
        for c in range(1, COLS + 1):
            ws.cell(r, c).value = None
    return True, counts, removed


def sort_bytes(data, keep_skus=None):
    wb = openpyxl.load_workbook(io.BytesIO(data))
    ws = wb.worksheets[0]
    changed, counts, removed = sort_sheet(ws, keep_skus)
    if not changed:
        return None, counts, removed
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue(), counts, removed


def git(*args, input=None, env=None, check=True):
    r = subprocess.run(['git', *args], cwd=REPO, input=input, capture_output=True, env=env)
    if check and r.returncode != 0:
        raise RuntimeError(f"git {' '.join(args)} 실패: {r.stderr.decode('utf-8', 'replace').strip()}")
    return r


def report(counts, removed):
    print('묶음별: ' + ', '.join(f'{k} {v}' for k, v in counts.items()))
    for r, a, b, why in removed:
        print(f'  뺀 행 {r}: {a or ""} {b or ""} {why}')


def push_sorted(dry):
    keep = margin_skus()
    for attempt in range(3):
        git('fetch', '-q', 'origin', BRANCH)
        base = git('rev-parse', f'origin/{BRANCH}').stdout.decode().strip()
        data = git('show', f'{base}:{PATH_IN_REPO}').stdout
        new, counts, removed = sort_bytes(data, keep)
        report(counts, removed)
        if new is None:
            print('이미 정렬돼 있음 — 변경 없음')
            return 0
        if dry:
            print('(dry-run: push 안 함)')
            return 0
        blob = git('hash-object', '-w', '--stdin', input=new).stdout.decode().strip()
        with tempfile.TemporaryDirectory() as td:
            env = dict(os.environ, GIT_INDEX_FILE=str(Path(td) / 'index'))
            git('read-tree', base, env=env)
            git('update-index', '--cacheinfo', f'100644,{blob},{PATH_IN_REPO}', env=env)
            tree = git('write-tree', env=env).stdout.decode().strip()
        commit = git('commit-tree', tree, '-p', base, '-m', '이슈제품 자동 정렬' + (f' (정리 {len(removed)}행)' if removed else '')).stdout.decode().strip()
        r = git('push', '-q', 'origin', f'{commit}:refs/heads/{BRANCH}', check=False)
        if r.returncode != 0:
            print(f'push 거부(그사이 다른 커밋) → 다시 시도 {attempt + 1}/3')
            continue
        print(f'push 완료 {commit[:7]}')
        # 로컬 main 따라가기: fast-forward 될 때만 (고치는 중인 파일과 겹치면 git 이 거부 → 그대로 둠)
        if git('rev-parse', '--abbrev-ref', 'HEAD').stdout.decode().strip() == BRANCH:
            ff = git('merge', '--ff-only', '-q', commit, check=False)
            print('로컬 main 갱신' if ff.returncode == 0 else '로컬 main 은 그대로 (다음 pull 때 따라옴)')
        return 0
    print('push 3번 거부 — 다음 실행에서 다시 정렬')
    return 1


def main():
    args = sys.argv[1:]
    if '--file' in args:
        p = Path(args[args.index('--file') + 1])
        new, counts, removed = sort_bytes(p.read_bytes(), None if '--no-margin' in args else margin_skus())
        report(counts, removed)
        if new is None:
            print('이미 정렬돼 있음')
        elif '--dry-run' not in args:
            p.write_bytes(new)
            print(f'저장: {p}')
        return 0
    return push_sorted('--dry-run' in args)


if __name__ == '__main__':
    sys.exit(main())
