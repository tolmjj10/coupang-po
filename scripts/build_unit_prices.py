"""
발주 탭 입고액 패널의 보조 단가표 생성: settlement/unit_prices.json

마진테이블에 없는 SKU(삼대오백 등 타 브랜드)도 쿠팡 실입고에는 잡히므로,
정산 파일3(Coupang_Stocked_Data_List_*.xlsx)의 SKU별 '단가'(VAT 포함, 최신 월 우선)를 모아 둔다.
po.html 단가 우선순위: 마진테이블 매입가 → 오늘 발주 CSV 매입가 → 이 파일.

실행: python scripts/build_unit_prices.py   (새 달 파일3을 settlement_files/3/ 에 넣은 뒤)
"""
import json, re, sys, datetime as dt
try:
    sys.stdout.reconfigure(encoding='utf-8')
except Exception:
    pass
from pathlib import Path
import openpyxl

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / 'settlement_files' / '3'
OUT = ROOT / 'settlement' / 'unit_prices.json'


def num(v):
    try:
        return float(str(v).replace(',', ''))
    except Exception:
        return 0.0


def main():
    files = sorted(SRC.glob('Coupang_Stocked_Data_List*.xlsx'))
    if not files:
        sys.exit(f'[err] 파일3 없음: {SRC}')
    prices, months = {}, []
    for f in files:  # 오래된 → 최신, 뒤에서 덮어써 최신 단가 유지
        ws = openpyxl.load_workbook(f, data_only=True).worksheets[0]
        it = ws.iter_rows(values_only=True)
        head = list(next(it))
        if 'SKU번호' not in head or '단가' not in head:
            print(f'[skip] 헤더 다름: {f.name}')
            continue
        i_sku, i_unit, i_kind = head.index('SKU번호'), head.index('단가'), head.index('구분')
        n = 0
        for r in it:
            if r[i_kind] != '발주':
                continue
            sku = str(r[i_sku] or '').strip()
            unit = num(r[i_unit])
            if sku and unit > 0:
                prices[sku] = round(unit)
                n += 1
        m = re.search(r'(\d{4}-\d{2})-\d{2}~', f.name)
        months.append(m.group(1) if m else f.name)
        print(f'{f.name}: {n}행')
    OUT.write_text(json.dumps({
        '_source': '정산 파일3 Coupang_Stocked_Data_List 단가(VAT 포함), 최신 월 우선',
        '_months': months,
        '_updated_at': dt.date.today().isoformat(),
        'prices': dict(sorted(prices.items())),
    }, ensure_ascii=False, indent=0), encoding='utf-8')
    print(f'[ok] {OUT} - SKU {len(prices)}개')


if __name__ == '__main__':
    main()
