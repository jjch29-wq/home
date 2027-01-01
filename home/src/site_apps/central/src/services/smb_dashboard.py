"""Read-only SMB dashboard combining work-period results with current balances."""
from collections import defaultdict
from math import isfinite

from site_apps.central.src.services.smb_monthly_review import review_month
from site_apps.central.src.services.smb_profit import analyze_period, period_records, summarize
from site_apps.central.src.services.smb_receivables import Ledger
from site_apps.central.src.services.smb_statement_exporter import _clean_str, _to_float


def dashboard(frame, profile, year="전체", month="전체", company="전체"):
    if profile.site_type != "smb_general":
        raise ValueError("중소업체 프로필 전용입니다.")
    data, undated = period_records(frame, year, month, company)
    review = review_month(frame, year, month, company)
    quantities = defaultdict(float)
    for rec in data.to_dict("records"):
        qty = _to_float(rec.get("검사량"))
        if not isfinite(qty) or not qty:
            continue
        method = _clean_str(rec.get("검사방법")).upper() or "미지정"
        unit = _clean_str(rec.get("Unit")) or _clean_str(rec.get("단위")) or "미지정"
        quantities[method, unit.upper()] += qty

    ledger = Ledger(profile)
    names = {c["client_id"]: _clean_str(c.get("name")) for c in ledger.store["clients"]}
    ids = [key for key, name in names.items() if company == "전체" or name == company]
    balances = ledger.balances()
    outstanding = [(key, names[key] or key, *balances[key]) for key in ids
                   if key in balances and balances[key][2] > 0]
    outstanding.sort(key=lambda row: (-row[4], row[1]))
    profit_error = ""
    try:
        rows = analyze_period(data, ledger.store, year, month, company)
    except ValueError as exc:
        rows = []
        profit_error = str(exc)
    totals = summarize(rows)
    return dict(total=totals[0] if totals else None, profit_error=profit_error,
                companies=summarize(rows, "company"), months=summarize(rows, "period"),
                quantities=sorted(quantities.items()), review=review, undated=undated,
                outstanding=outstanding, matches=ids,
                unpaid=sum(row[4] for row in outstanding) if any(key in balances for key in ids) else None)
