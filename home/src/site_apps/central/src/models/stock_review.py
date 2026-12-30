"""Read-only stock review based on the same allocations as the inventory tab."""
from collections import Counter, defaultdict
from datetime import date, timedelta
from math import isclose

import pandas as pd

from site_apps.central.src.models.stock_calculation import (
    auto_transaction_item, build_stock_lookups, chemical_key, stock_breakdown,
)


def review_stock(app, today=None):
    today = today or date.today()
    start = (today - timedelta(days=29)).isoformat()
    end = today.isoformat()
    clean = app.clean_nan
    materials = app.materials_df.to_dict('records')
    ids = Counter(app.normalize_id(m.get('MaterialID')) for m in materials)
    master = {app.normalize_id(m.get('MaterialID')): m for m in materials}
    traces = []
    lookups = build_stock_lookups(app, usage_trace=traces)
    ledger = {}
    recent = defaultdict(float)
    last_in = {}

    def event(mid, row, orphan=''):
        dt = pd.to_datetime(row.get('Date'), errors='coerce')
        day = '' if pd.isna(dt) else dt.date().isoformat()
        site = clean(row.get('Site', ''))
        key = (mid, day, site, orphan)
        return ledger.setdefault(key, dict(mid=mid, day=day, site=site, orphan=orphan,
                                           incoming=0., manual=0., used=0., auto=0.,
                                           expected=0., notes=[], flags=[]))

    for row in app.transactions_df.to_dict('records'):
        mid = app.normalize_id(row.get('MaterialID'))
        entry = event(mid, row)
        note = clean(row.get('Note', ''))
        kind = row.get('Type')
        try:
            qty = float(str(row['Quantity']).replace(',', ''))
            if pd.isna(qty):
                raise ValueError
        except (TypeError, ValueError, KeyError):
            entry['flags'].append('입출고 수량 확인')
            continue
        if '자동 차감' in note:
            if kind == 'OUT':
                entry['auto'] += abs(qty)
            else:
                entry['flags'].append('자동 차감 유형 확인')
        elif kind == 'IN':
            entry['incoming'] += qty
            if qty > 0:
                last_in[mid] = max(last_in.get(mid, ''), entry['day'])
        elif kind == 'OUT':
            entry['manual'] += qty
        else:
            entry['flags'].append('입출고 유형 확인')
        entry['notes'].append(f"{kind} {qty:g} {note}".strip())

    for mid, row, amount, chemical in traces:
        mat = master.get(mid, {})
        item, model = (clean(mat.get(field, '')) for field in ('품목명', '모델명'))
        if not chemical and chemical_key(item + model) in lookups[4]:
            continue  # stock_breakdown uses only the chemical allocation here
        orphan = '' if mid else chemical or row.get('NormName') or clean(row.get('MaterialID')) or '미지정'
        entry = event(mid, row, orphan)
        entry['used'] += amount
        method = clean(row.get('검사방법', '')).upper()
        if method != 'PAUT' and auto_transaction_item(item, model):
            entry['expected'] += amount
        company = clean(row.get('회사코드', ''))
        entry['notes'].append(f"사용 {company} {method} {chemical or item} {amount:g}".strip())
        if start <= entry['day'] <= end:
            recent[mid] += amount

    counts = Counter()
    for entry in ledger.values():
        mid = entry['mid']
        if not mid or mid not in master:
            entry['flags'].append('품목 미연결')
        elif ids[mid] > 1:
            entry['flags'].append('품목 ID 중복')
        elif not isclose(entry['expected'], entry['auto'], abs_tol=1e-6):
            entry['flags'].append('자동 차감 차이')
            if not entry['used']:
                entry['notes'].append('자동 기록만 있습니다. 사용 내역 삭제 또는 날짜·현장 변경 여부를 확인하세요.')
            elif entry['auto'] > entry['expected']:
                entry['notes'].append('자동 기록이 대상보다 많습니다. 수량 수정 또는 중복 기록 여부를 확인하세요.')
            else:
                entry['notes'].append('자동 기록이 대상보다 적습니다. 품목 연결과 수량 변경 여부를 확인하세요.')
        if not entry['day']:
            entry['flags'].append('날짜 확인')
        if entry['flags']:
            counts[mid] += 1
        entry['manual'] *= 1 if lookups[1].get(mid, 0) >= 0 else -1

    summaries = []
    for mat in materials:
        mid = app.normalize_id(mat.get('MaterialID'))
        totals = stock_breakdown(app, mat, lookups)
        current = totals['current_stock']
        name = clean(mat.get('품목명', ''))
        model = clean(mat.get('모델명', ''))
        flags = []
        try:
            limit = float(clean(mat.get('재고하한', '')).replace(',', '') or 0)
        except ValueError:
            limit = 0
            flags.append('하한 확인')
        limit = limit if limit > 0 else 10
        if not mid or ids[mid] > 1:
            flags.append('ID 확인')
        if current < 0:
            flags.append('음수 재고')
        elif mat.get('Active', 1) != 0 and (app._is_consumable_material(name + model, '') or chemical_key(name + model)):
            if current < limit:
                flags.append('하한 미만')
            elif current - recent[mid] < limit:
                flags.append('30일 내 하한 예상')
        if counts[mid]:
            flags.append(f'이력 확인 {counts[mid]}건')
        summaries.append(dict(mid=mid, name=name, model=model, company=clean(mat.get('회사코드', '')),
                              warehouse=clean(mat.get('창고', '')), unit=clean(mat.get('관리단위', '')),
                              limit=limit, recent=recent[mid], last_in=last_in.get(mid, ''), flags=flags, **totals))
    return summaries, sorted(ledger.values(), key=lambda e: e['day'], reverse=True)
