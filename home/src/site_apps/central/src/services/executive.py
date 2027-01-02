"""Cumulative operations and post-execution budget metrics across all NDT-Pro profiles. Never post ledger entries."""
from collections import Counter, defaultdict
import csv
from dataclasses import dataclass
from datetime import datetime
import json
import os
from pathlib import Path

import pandas as pd

from . import power_daily_profit as power
from .smb_budget import calculate


@dataclass(frozen=True)
class Metrics:
    name: str
    revenue: int | None = None
    approved: int | None = None
    pending: int | None = None
    cost: int | None = None
    fees: int | None = None

    @property
    def profit(self):
        if self.revenue is not None and self.cost is not None:
            return self.revenue - self.cost

    @property
    def margin(self):
        if self.revenue and self.profit is not None:
            return self.profit * 100 / self.revenue


@dataclass(frozen=True)
class SiteReport:
    profile_id: str
    display_name: str
    summary: Metrics
    details: tuple[Metrics, ...]
    notes: tuple[str, ...]
    error: str = ''
    is_current: bool = False
    stamp: datetime | None = None


def total(rows, name='합계'):
    """A missing amount must never silently become zero in a consolidated KPI."""
    def combine(key):
        values = [getattr(row, key) for row in rows]
        return sum(values) if values and None not in values else None
    return Metrics(name, *(combine(key) for key in ('revenue', 'approved', 'pending', 'cost', 'fees')))


def aggregate_summary(rows, name='전체 합계'):
    """Combine multi-site metrics safely without distorting profit when one site lacks cost data."""
    if not rows:
        return Metrics(name), []
    notes = []

    def sum_known(key):
        vals = [getattr(r, key) for r in rows if getattr(r, key) is not None]
        return sum(vals) if vals else None

    paired = [r for r in rows if r.revenue is not None and r.cost is not None]
    unpaired_names = [
        r.name for r in rows
        if (r.revenue is None) != (r.cost is None)
    ]
    missing_both_names = [
        r.name for r in rows
        if r.revenue is None and r.cost is None
    ]
    if paired:
        revenue = sum(r.revenue for r in paired)
        cost = sum(r.cost for r in paired)
        if unpaired_names:
            notes.append(f"매출·원가 미확정 제외({', '.join(unpaired_names)}) · 확정 {len(paired)}곳 기준 손익")
        elif missing_both_names:
            notes.append(f"실적 없음/미확인({', '.join(missing_both_names)})")
    else:
        revenue = sum_known('revenue')
        cost = sum_known('cost')
        if unpaired_names:
            notes.append(f"원가 또는 매출 미확인({', '.join(unpaired_names)})")

    approved = sum_known('approved')
    pending = sum_known('pending')
    fees = sum_known('fees')
    return Metrics(name, revenue=revenue, approved=approved, pending=pending, cost=cost, fees=fees), notes


def _clean_money(value):
    if value is None or pd.isna(value):
        return 0.0
    text = str(value).replace(',', '').replace('원', '').strip()
    if not text or text.lower() in ('nan', 'none', '-'):
        return 0.0
    try:
        return float(text)
    except ValueError:
        return 0.0


def budget_values(frame):
    result = {}
    if frame is None or frame.empty:
        return result
    for row in frame.to_dict('records'):
        name = str(row.get('Site', '')).strip()
        if not name or name.lower() == 'nan':
            continue
        if name in result:
            raise ValueError(f'{name} 실행예산이 두 건 이상입니다. 중복 여부를 확인하세요.')
        def money(key):
            value = row.get('Actual_' + key)
            return 0 if pd.isna(value) or value == '' else float(str(value).replace(',', ''))
        revenue = money('Revenue') or money('UnitPrice')
        cost_fields = ('LaborCost', 'MaterialCost', 'Expense', 'OutsourceCost')
        costs = [money(key) for key in cost_fields]
        amounts = calculate(revenue, *costs)
        complete = all(not pd.isna(row.get('Actual_' + key)) and str(row['Actual_' + key]).strip()
                       for key in cost_fields)
        result[name] = (amounts['revenue'] if revenue else None,
                        amounts['cost'] if complete and any(costs) else None)
    return result


def power_rows(profile, frame, budgets, scopes, scope_map, claims):
    """Assign approval amounts to their own source, retaining unlinked work separately."""
    fees, pending, approved = Counter(), Counter(), Counter()
    allocated = Counter()
    links, paid_scope = {}, {}
    notes = []
    skipped = unlinked = unpriced = 0
    records = frame.to_dict('records') if frame is not None and not frame.empty else []
    for row in records:
        site = str(row.get('Site', '')).strip()
        if site not in {profile.work_site_name, '신인천', power.ALL_SCOPES_LABEL, *scopes}:
            skipped += 1
            continue
        group = power.row_power_scope(row, scope_map) or '호기 미분류'
        day = pd.to_datetime(row.get('Date'), errors='coerce')
        if pd.isna(day):
            raise ValueError('작업일이 없는 일일기록을 확인하세요.')
        key = power.source_id(row)
        fee = power.amount(row.get('검사비'))
        fees[group] += fee
        if not key:
            unlinked += 1
            continue
        if key in links:
            raise ValueError(f'{day:%Y-%m-%d} 검사일보가 중복 연결되어 집계를 중단했습니다.')
        if not power.amount(row.get('단가')):
            unpriced += 1
        links[key] = (day.date(), group, fee)

    for claim in claims:
        for source in claim['sources']:
            key, scope = source['id'], source['scope']
            if paid_scope.setdefault(key, scope) != scope:
                raise ValueError('동일 검사일보의 승인 호기가 일치하지 않습니다.')
        for day, key, value in power.claim_allocations(claim):
            group = paid_scope[key]
            if key in links:
                workday, unit, fee = links[key]
                if workday != day or (unit != '호기 미분류' and unit != group):
                    raise ValueError(f'{day} 승인 근거와 작업일 또는 호기가 다릅니다.')
            allocated[key] += value
            approved[group] += value
    for key, (_, group, fee) in links.items():
        pending[group] += max(0, fee - allocated[key])
    for count, text in ((skipped, '대상 외 현장 제외'), (unlinked, '검사일보 연결 없음 · 미청구 후보 제외'),
                        (unpriced, '단가 미연결'), (len(allocated.keys() - links.keys()), '대응 기록 없는 승인 근거')):
        if count:
            notes.append(f'{text} {count}건')
    groups = list(dict.fromkeys([*scopes, *fees, *approved]))
    rows = []
    for group in groups:
        revenue, cost = budgets.get(group, (None, None))
        rows.append(Metrics(group, revenue, approved[group], pending[group], cost, fees[group]))
    combined = total([row for row in rows if row.name in fees or row.name in approved
                      or row.revenue is not None or row.cost is not None] or rows, '신인천')
    # The all-unit budget is a single alternative to summing individual budgets.
    overall = next((budgets[key] for key in (power.ALL_SCOPES_LABEL, profile.work_site_name, '신인천')
                    if key in budgets and budgets[key] != (None, None)), None)
    if overall:
        combined = Metrics('신인천', overall[0], combined.approved, combined.pending, overall[1], combined.fees)
        notes.append('사후매출·원가는 전체 예산 우선 적용')
    return combined, rows, notes


def apply_preview(app, budgets):
    preview = getattr(app, '_power_actual_preview', None)
    if not preview:
        return []
    site, start, end, source, original_budget, amounts = preview
    if not original_budget.equals(app.budget_df):
        return []
    if not source.equals(app.daily_usage_df):
        return ['일일기록 변경 · 실행예산에서 실적을 다시 집계하세요']
    dates = pd.to_datetime(source['Date'], errors='coerce').dt.normalize()
    if not dates.between(start, end).all():
        full = power.filter_power_daily_rows(app.site_profile, source, dates.min(), dates.max(), site)
        if not full['_date_ts'].between(start, end).all():
            return [f'{site} 일부 기간 실적은 누계에서 제외 · 전체 기간으로 다시 집계하세요']
    if budgets.get(site) == amounts:
        return []
    if site != power.ALL_SCOPES_LABEL and any(
            budgets.get(k, (None, None)) != (None, None)
            for k in (power.ALL_SCOPES_LABEL, app.site_profile.work_site_name, '신인천')):
        return []
    budgets[site] = amounts
    return [f'{site} 실행예산 실적 미리보기(저장 전) · {start:%Y-%m-%d}~{end:%Y-%m-%d}']


def smb_report(profile, daily_df, budget_df, *, materials_df=None, base_salaries=None, vehicles=None):
    """Aggregate SMB companies from daily records, confirmed/auto-estimated monthly costs, and receivables."""
    from .smb_budget import build_dashboard_profit_view
    from .smb_receivables import Ledger

    notes = []
    profit_view = build_dashboard_profit_view(
        daily_df if daily_df is not None else pd.DataFrame(),
        profile,
        year='전체',
        month='전체',
        company='전체',
        include_estimated=True,
        materials_df=materials_df,
        base_salaries=base_salaries,
        vehicles=vehicles,
    )

    billed_by_company = defaultdict(int)
    try:
        ledger = Ledger(profile)
        names = {
            c.get('client_id'): str(c.get('name') or '').strip()
            for c in ledger.store.get('clients', [])
        }
        for cid, (billed, _paid, _unpaid) in ledger.balances().items():
            cname = names.get(cid) or cid
            if cname:
                billed_by_company[cname] += int(billed)
    except Exception:
        pass

    company_map = {}
    confirmed_cnt = 0
    estimated_cnt = 0
    for item in profit_view.get('companies', []):
        cname = str(item.get('label') or '').strip() or '(업체 미지정)'
        sales = int(item.get('sales') or 0)
        expense = int(item['expense']) if item.get('expense') is not None else None
        invoiced = int(billed_by_company.get(cname, 0))
        pending = max(0, sales - invoiced)
        if item.get('unconfirmed'):
            estimated_cnt += int(item['unconfirmed'])
        else:
            confirmed_cnt += 1
        company_map[cname] = Metrics(
            name=cname,
            revenue=sales,
            approved=invoiced,
            pending=pending,
            cost=expense,
            fees=sales,
        )

    # Also surface any company saved only in Budget (without daily_usage rows yet)
    try:
        saved_budgets = budget_values(budget_df)
    except ValueError:
        saved_budgets = {}
    for site_name, (rev, cost) in saved_budgets.items():
        if site_name in company_map or (rev is None and cost is None):
            continue
        invoiced = int(billed_by_company.get(site_name, 0))
        company_map[site_name] = Metrics(
            name=site_name,
            revenue=rev,
            approved=invoiced,
            pending=max(0, (rev or 0) - invoiced) if rev is not None else None,
            cost=cost,
            fees=rev,
        )

    rows = sorted(company_map.values(), key=lambda r: (-(r.revenue or 0), r.name))
    display_name = getattr(profile, 'display_name', '') or '중소업체 건별/일식'
    if not rows:
        return Metrics(display_name), [], ['등록된 중소업체 실적·예산이 없습니다.']

    combined, agg_notes = aggregate_summary(rows, display_name)
    detail_note = f'시공사 {len(rows)}곳'
    if estimated_cnt:
        detail_note += f' (미확정 {estimated_cnt}건 자동추정 사후원가 포함 · 간접비 17%)'
    else:
        detail_note += ' (확정 월원가 기준 · 간접비 17% 포함)'
    notes.append(detail_note)
    notes.extend(agg_notes)
    return combined, rows, notes


def _central_approved_amount(billing_cfg):
    """Extract finalized prior billing amount (inspection fee basis) from central config.json."""
    if not isinstance(billing_cfg, dict):
        return None
    state = billing_cfg.get('BILLING_STATE')
    if not isinstance(state, dict):
        return None
    contract = state.get('contract')
    if isinstance(contract, dict) and contract:
        vals = []
        for entry in contract.values():
            if isinstance(entry, dict) and 'prev' in entry:
                vals.append(int(round(_clean_money(entry.get('prev')))))
        if vals and sum(vals) > 0:
            return sum(vals)
    total_block = state.get('total')
    if isinstance(total_block, dict) and 'prev' in total_block:
        prev_val = int(round(_clean_money(total_block.get('prev'))))
        if prev_val > 0:
            return prev_val
    return None


def _load_central_sources():
    """Load Central's own daily_work_history.json and config.json regardless of active profile."""
    from ..data_sync import get_business_data_dir, get_data_dir

    history = {}
    billing_cfg = {}
    data_dir = ''
    biz_dir = ''
    try:
        data_dir = get_data_dir()
    except Exception:
        pass
    try:
        biz_dir = get_business_data_dir()
    except Exception:
        pass

    for candidate in (
        os.path.join(data_dir, 'daily_work_history.json') if data_dir else '',
        os.path.join(biz_dir, 'daily_work_history.json') if biz_dir else '',
    ):
        if candidate and os.path.isfile(candidate):
            try:
                loaded = json.loads(Path(candidate).read_text(encoding='utf-8-sig'))
                if isinstance(loaded, dict):
                    history = loaded
                    break
            except Exception:
                pass

    default_cfg_path = Path(__file__).resolve().parent.parent / 'config.json'
    for candidate in (
        os.path.join(biz_dir, 'config.json') if biz_dir else '',
        os.path.join(data_dir, 'config.json') if data_dir else '',
        str(default_cfg_path),
    ):
        if candidate and os.path.isfile(candidate):
            try:
                loaded = json.loads(Path(candidate).read_text(encoding='utf-8-sig'))
                if isinstance(loaded, dict) and loaded:
                    billing_cfg = loaded
                    break
            except Exception:
                pass

    if not billing_cfg:
        try:
            from ..ndt_billing_tab import DEFAULT_CONFIG
            billing_cfg = dict(DEFAULT_CONFIG)
        except Exception:
            billing_cfg = {}
    return history, billing_cfg


def _estimate_power_frame_actuals(frame, *, materials_df=None, base_salaries=None, vehicles=None):
    """Estimate post-execution (revenue, total_cost) for Sinincheon DailyUsage rows without saved Budget."""
    if frame is None or frame.empty:
        return None
    from .ot_calculator import ot_breakdown
    from .smb_budget import (
        DEFAULT_BASE_SALARIES, DEFAULT_MATERIAL_PRICES, DEFAULT_OT_RATES,
        DEFAULT_RANKS, DEFAULT_WORKER_RANK_MAP, _clean_str, _to_float,
    )

    salaries = dict(DEFAULT_BASE_SALARIES)
    if base_salaries:
        for k, v in base_salaries.items():
            if v:
                salaries[k] = float(v)

    default_chem_items = [
        ('PT 약품', '세척제', 'CAN', 1500),
        ('PT 약품', '침투제', 'CAN', 2300),
        ('PT 약품', '현상제', 'CAN', 2000),
        ('MT 약품', '백색페인트', 'CAN', 2350),
        ('MT 약품', '흑색자분', 'CAN', 1800),
    ]

    revenue = 0.0
    rank_worker_dates = {r: defaultdict(set) for r in DEFAULT_RANKS}
    ot_hours = {'연장근무': 0.0, '야간근무': 0.0, '휴일근무': 0.0}
    seen_ot_keys = set()
    material_usage_sums = [0.0] * len(DEFAULT_MATERIAL_PRICES)
    linked_quantities = defaultdict(float)
    seen_linked_sources = set()
    vehicle_dates_map = defaultdict(set)
    actual_dates = set()
    rt_dates = set()
    paut_dates = set()
    paut_manual_dates = set()
    paut_cobra_dates = set()
    mt_dates = set()
    total_film_count = 0.0

    vehicle_map = {str(v).split('(')[0].strip(): str(v) for v in (vehicles or []) if str(v).strip()}
    mat_lookup = {}
    if materials_df is not None and not materials_df.empty and 'MaterialID' in materials_df.columns:
        for rec in materials_df.to_dict('records'):
            mid = rec.get('MaterialID')
            if pd.notna(mid):
                mat_lookup[str(mid).strip()] = f"{_clean_str(rec.get('품목명'))} {_clean_str(rec.get('모델명'))}"

    ndt_cols = (
        ('NDT_세척제', 0), ('NDT_침투제', 1), ('NDT_현상제', 2),
        ('NDT_백색페인트', 3), ('NDT_페인트', 3),
        ('NDT_흑색자분', 4), ('NDT_자분', 4),
    )

    for row in frame.to_dict('records'):
        day = pd.to_datetime(row.get('Date'), errors='coerce')
        if pd.isna(day):
            continue
        date_key = day.date()
        actual_dates.add(date_key)
        revenue += _to_float(row.get('검사비'))
        total_film_count += _to_float(row.get('FilmCount'))

        method = _clean_str(row.get('검사방법')).upper()
        equip_text = f"{_clean_str(row.get('장비명'))} {_clean_str(row.get('보조장비'))}".upper()
        if method == 'RT':
            rt_dates.add(date_key)
        if method == 'PAUT' or 'PAUT' in equip_text:
            paut_dates.add(date_key)
            if 'COBRA' in equip_text:
                paut_cobra_dates.add(date_key)
            elif 'MANUAL' in equip_text or 'JIREH' in equip_text or 'SCANNER' in equip_text:
                paut_manual_dates.add(date_key)
        if method == 'MT' or 'YOKE' in equip_text or '요크' in equip_text:
            mt_dates.add(date_key)

        for slot in range(1, 11):
            suffix = '' if slot == 1 else str(slot)
            worker = _clean_str(row.get('User' + suffix))
            if not worker:
                continue
            matched_rank = next((r for r in DEFAULT_RANKS if r in worker), None)
            if matched_rank is None:
                for name_key, rk in DEFAULT_WORKER_RANK_MAP.items():
                    if name_key in worker:
                        matched_rank = rk
                        break
            if matched_rank:
                rank_worker_dates[matched_rank][worker].add(date_key)
            wt = _clean_str(row.get('WorkTime' + suffix))
            ot_raw = _clean_str(row.get('OT' + suffix))
            ot_key = (date_key, worker, wt, ot_raw)
            if (wt or ot_raw) and ot_key not in seen_ot_keys:
                seen_ot_keys.add(ot_key)
                try:
                    br = ot_breakdown(wt, row.get('Date'), ot_raw)
                    for k_ot, hrs in br.get('by_type', {}).items():
                        if k_ot in ot_hours:
                            ot_hours[k_ot] += float(hrs or 0.0)
                    if not br.get('by_type') and br.get('hours'):
                        ot_hours['연장근무'] += float(br['hours'])
                except Exception:
                    pass

        for col_name, idx_m in ndt_cols:
            material_usage_sums[idx_m] += _to_float(row.get(col_name))

        src_id = power.source_id(row)
        if src_id and src_id not in seen_linked_sources:
            seen_linked_sources.add(src_id)
            try:
                chems, _ = power.budget_chemicals(row, default_chem_items)
                for idx_c, qty_c in chems.items():
                    linked_quantities[idx_c] += float(qty_c or 0.0)
            except Exception:
                pass

        raw_v = _clean_str(row.get('차량번호'))
        if raw_v:
            for v_item in raw_v.replace('||', ',').split(','):
                v_clean = v_item.strip()
                if v_clean:
                    vehicle_dates_map[vehicle_map.get(v_clean, v_clean)].add(date_key)

    if not actual_dates:
        return None

    regular_labor = 0.0
    for rk, w_map in rank_worker_dates.items():
        total_days = sum(len(ds) for ds in w_map.values())
        if total_days > 0:
            regular_labor += total_days * round(salaries.get(rk, 0.0) / 240.0)
    ot_labor = sum(ot_hours[k] * DEFAULT_OT_RATES[k] for k in DEFAULT_OT_RATES)
    labor_total = regular_labor + ot_labor

    if total_film_count > 0:
        material_usage_sums[7] = total_film_count / 250.0
        material_usage_sums[8] = total_film_count / 250.0
        material_usage_sums[9] = total_film_count / 500.0
    material_usage_sums[10] = 1.0 if rt_dates else 0.0
    for idx_c, qty_c in linked_quantities.items():
        if idx_c < len(material_usage_sums):
            material_usage_sums[idx_c] += qty_c
    material_total = sum(q * p for q, p in zip(material_usage_sums, DEFAULT_MATERIAL_PRICES))

    actual_days = len(actual_dates)
    total_vehicle_days = sum(len(ds) for ds in vehicle_dates_map.values())
    starex_days = sum(len(ds) for v, ds in vehicle_dates_map.items() if '스타렉스' in v)
    toptruck_days = sum(len(ds) for v, ds in vehicle_dates_map.items() if '탑차' in v)

    site_expense = (
        total_vehicle_days * 6667.0
        + actual_days * 3333.0
        + actual_days * 1667.0
        + len(rt_dates) * 35714.0
    )
    insurance = labor_total * 0.108644
    depreciation = (
        len(paut_dates) * (5333333.0 / 120.0)
        + len(paut_manual_dates) * (666667.0 / 120.0)
        + len(paut_cobra_dates) * (2000000.0 / 120.0)
        + len(mt_dates) * (2222.0 / 10.0)
        + toptruck_days * (500000.0 / 30.0)
        + starex_days * (2666667.0 / 160.0)
    )
    expense_total = site_expense + insurance + depreciation

    if labor_total <= 0 and material_total <= 0 and expense_total <= 0:
        return None
    amounts = calculate(revenue, labor_total, material_total, expense_total, 0)
    return (amounts['revenue'] if revenue else None, amounts['cost'] if amounts['cost'] else None)


def _fill_estimated_power_budgets(profile, daily_df, budgets, scopes, scope_map, *,
                                  materials_df=None, base_salaries=None, vehicles=None):
    """Fill unsaved Sinincheon scope/overall budgets using DailyUsage auto-estimation."""
    if daily_df is None or daily_df.empty:
        return []
    has_overall_saved = any(
        budgets.get(k, (None, None)) != (None, None)
        for k in (power.ALL_SCOPES_LABEL, profile.work_site_name, '신인천')
    )
    if has_overall_saved:
        return []

    dates = pd.to_datetime(daily_df.get('Date', pd.NaT), errors='coerce').dropna()
    if dates.empty:
        return []
    start_ts, end_ts = dates.min(), dates.max()
    estimated_scopes = []
    for scope in scopes:
        if budgets.get(scope, (None, None)) != (None, None):
            continue
        sub = power.filter_power_daily_rows(profile, daily_df, start_ts, end_ts, scope)
        if sub.empty:
            continue
        est = _estimate_power_frame_actuals(
            sub, materials_df=materials_df, base_salaries=base_salaries, vehicles=vehicles,
        )
        if est and est != (None, None):
            budgets[scope] = est
            estimated_scopes.append(scope)

    if estimated_scopes and not any(
        budgets.get(k, (None, None)) != (None, None)
        for k in (power.ALL_SCOPES_LABEL, profile.work_site_name, '신인천')
    ):
        all_sub = power.filter_power_daily_rows(
            profile, daily_df, start_ts, end_ts, power.ALL_SCOPES_LABEL,
        )
        est_all = _estimate_power_frame_actuals(
            all_sub, materials_df=materials_df, base_salaries=base_salaries, vehicles=vehicles,
        )
        if est_all and est_all != (None, None):
            budgets[power.ALL_SCOPES_LABEL] = est_all
        return [f"저장 전 일일기록 기준 자동추정 사후원가 포함 ({', '.join(estimated_scopes)} · 간접비 17%)"]
    return []


def central_report(profile, daily_df, budget_df, *, materials_df=None, settings_df=None,
                   vehicles=None, base_salaries=None, history=None, billing_cfg=None):
    """Aggregate Central branch using 감독일보 P&L (with 17% indirect) and saved budgets."""
    from .pnl_dashboard_service import build_pnl_report

    display_name = getattr(profile, 'display_name', '') or '한국지역난방 중앙지사'
    notes = []

    if history is None or billing_cfg is None:
        loaded_history, loaded_cfg = _load_central_sources()
        if history is None:
            history = loaded_history
        if billing_cfg is None:
            billing_cfg = loaded_cfg

    approved = _central_approved_amount(billing_cfg)

    if history:
        pnl = build_pnl_report(
            history=history,
            daily_usage_df=daily_df,
            materials_df=materials_df,
            billing_config=billing_cfg or {},
            base_salaries=base_salaries,
            budget_df=budget_df,
            settings_df=settings_df,
            vehicles=vehicles,
            include_indirect=True,
            include_unlogged_days=False,
        )
        summary = pnl.get('summary', {})
        daily_rows = pnl.get('daily_rows', [])
        if daily_rows:
            revenue = int(summary.get('revenue') or 0)
            cost = int(summary.get('total_cost') or 0)
            by_month = defaultdict(lambda: [0, 0])
            for item in daily_rows:
                ym = str(item.get('date') or '')[:7]
                if ym:
                    by_month[ym][0] += int(item.get('revenue') or 0)
                    by_month[ym][1] += int(item.get('total_cost') or 0)
            rows = [
                Metrics(name=f'{ym} 월계', revenue=vals[0], cost=vals[1], fees=vals[0])
                for ym, vals in sorted(by_month.items(), reverse=True)
            ]
            pending = max(0, revenue - approved) if approved is not None else None
            combined = Metrics(
                name=display_name,
                revenue=revenue,
                approved=approved,
                pending=pending,
                cost=cost,
                fees=revenue,
            )
            notes.append(f'감독일보·일일일보 손익 기준 ({len(daily_rows)}작업일 · 간접비 17% 포함)')
            if approved is not None:
                notes.append('기성 승인액은 기성 정산 확정 누계 반영')
            return combined, rows, notes

    budgets = budget_values(budget_df)
    fees_val = None
    if daily_df is not None and not daily_df.empty and '검사비' in daily_df.columns:
        total_fees = int(round(sum(_clean_money(v) for v in daily_df['검사비'])))
        if total_fees > 0:
            fees_val = total_fees
    rows = [Metrics(site, revenue=values[0], cost=values[1]) for site, values in budgets.items()]
    if rows:
        combined = total(rows, display_name)
        combined = Metrics(
            combined.name,
            revenue=combined.revenue,
            approved=approved,
            pending=(max(0, (combined.revenue or 0) - approved)
                     if approved is not None and combined.revenue is not None else None),
            cost=combined.cost,
            fees=fees_val,
        )
        notes.append('실행예산 저장본 기준')
        return combined, rows, notes
    return Metrics(display_name, approved=approved, fees=fees_val), [], ['등록된 감독일보·사후 실행예산이 없습니다.']


def local_report(app):
    if getattr(app, '_inventory_load_failed', False):
        raise ValueError('자료 불러오기 실패 · 원본을 확인하세요.')
    profile = app.site_profile
    site_type = getattr(profile, 'site_type', '')
    if profile.profile_id == 'sinincheon':
        budgets = budget_values(app.budget_df)
        folder = Path(power.get_profile_data_dir(profile))
        if not folder.is_dir():
            raise ValueError('신인천 기성 이력 폴더에 연결할 수 없습니다.')
        claims = [c for path in sorted(folder.glob('power_claims_*.json')) for c in power.read_claim_history(path)]
        scopes = power.power_budget_scopes(profile)
        scope_map = power.load_inspection_scope_map(profile)
        preview = apply_preview(app, budgets)
        est_notes = _fill_estimated_power_budgets(
            profile, app.daily_usage_df, budgets, scopes, scope_map,
            materials_df=getattr(app, 'materials_df', None),
            base_salaries=app.get_base_salaries() if hasattr(app, 'get_base_salaries') else None,
            vehicles=getattr(app, 'vehicles', None),
        )
        combined, rows, notes = power_rows(profile, app.daily_usage_df, budgets, scopes, scope_map, claims)
        return combined, rows, preview + est_notes + notes

    base_salaries = app.get_base_salaries() if hasattr(app, 'get_base_salaries') else None
    materials_df = getattr(app, 'materials_df', None)
    settings_df = getattr(app, 'settings_df', None)
    vehicles = getattr(app, 'vehicles', None)

    if site_type == 'smb_general':
        return smb_report(
            profile,
            getattr(app, 'daily_usage_df', None),
            getattr(app, 'budget_df', None),
            materials_df=materials_df,
            base_salaries=base_salaries,
            vehicles=vehicles,
        )

    if getattr(profile, 'is_central', False):
        return central_report(
            profile,
            getattr(app, 'daily_usage_df', None),
            getattr(app, 'budget_df', None),
            materials_df=materials_df,
            settings_df=settings_df,
            vehicles=vehicles,
            base_salaries=base_salaries,
        )

    budgets = budget_values(getattr(app, 'budget_df', None))
    rows = [Metrics(site, revenue=values[0], cost=values[1]) for site, values in budgets.items()]
    return total(rows, profile.display_name), rows, ['이 프로필은 사후 실행예산 기준 · 기성 연동 없음']


def _read_excel_frames(workbook_path):
    frames = {'DailyUsage': pd.DataFrame(), 'Budget': pd.DataFrame(), 'Settings': pd.DataFrame()}
    if not workbook_path or not os.path.isfile(workbook_path):
        return frames, False
    with pd.ExcelFile(workbook_path, engine='openpyxl') as book:
        for sheet in list(frames):
            if sheet in book.sheet_names:
                frames[sheet] = pd.read_excel(book, sheet_name=sheet)
    return frames, True


def _resolve_shared_inventory_path(app):
    db_path = getattr(app, 'db_path', None)
    if db_path and os.path.isfile(db_path):
        return os.path.abspath(db_path)
    try:
        from ..data_sync import get_business_data_dir
        candidate = os.path.join(get_business_data_dir(), 'Material_Inventory.xlsx')
        if os.path.isfile(candidate):
            return os.path.abspath(candidate)
    except Exception:
        pass
    return db_path or ''


def profile_report(profile, *, app=None, shared_db_path=None):
    """Build a read-only SiteReport for any registered profile without mutating live files."""
    now = datetime.now()
    current_id = getattr(getattr(app, 'site_profile', None), 'profile_id', None) if app is not None else None
    is_current = current_id == profile.profile_id
    display_name = getattr(profile, 'display_name', '') or profile.profile_id

    try:
        if is_current and app is not None:
            summary, details, notes = local_report(app)
            summary = Metrics(
                display_name,
                revenue=summary.revenue,
                approved=summary.approved,
                pending=summary.pending,
                cost=summary.cost,
                fees=summary.fees,
            )
            return SiteReport(profile.profile_id, display_name, summary, tuple(details), tuple(notes),
                              is_current=True, stamp=now)

        from .. import site_profile as sp
        shared_path = shared_db_path or _resolve_shared_inventory_path(app)
        ops_path = sp.resolve_operations_db_path(profile, shared_path)
        frames, exists = _read_excel_frames(ops_path)
        daily_df = frames['DailyUsage']
        budget_df = frames['Budget']
        settings_df = frames['Settings']
        materials_df = getattr(app, 'materials_df', None) if app is not None else None
        vehicles = getattr(app, 'vehicles', None) if app is not None else None
        base_salaries = app.get_base_salaries() if (app is not None and hasattr(app, 'get_base_salaries')) else None

        if profile.profile_id == 'sinincheon':
            if not exists:
                raise FileNotFoundError(f'신인천 업무 파일을 찾을 수 없습니다: {ops_path}')
            folder = Path(power.get_profile_data_dir(profile))
            if not folder.is_dir():
                raise FileNotFoundError('신인천 기성 이력 폴더에 연결할 수 없습니다.')
            claims = [c for p in sorted(folder.glob('power_claims_*.json')) for c in power.read_claim_history(p)]
            scopes = power.power_budget_scopes(profile)
            scope_map = power.load_inspection_scope_map(profile)
            budgets = budget_values(budget_df)
            est_notes = _fill_estimated_power_budgets(
                profile, daily_df, budgets, scopes, scope_map,
                materials_df=materials_df, base_salaries=base_salaries, vehicles=vehicles,
            )
            summary, details, notes = power_rows(profile, daily_df, budgets, scopes, scope_map, claims)
            notes = est_notes + notes
        elif getattr(profile, 'site_type', '') == 'smb_general':
            if not exists:
                raise FileNotFoundError(f'중소업체 업무 파일을 찾을 수 없습니다: {ops_path}')
            summary, details, notes = smb_report(
                profile, daily_df, budget_df,
                materials_df=materials_df,
                base_salaries=base_salaries,
                vehicles=vehicles,
            )
        elif getattr(profile, 'is_central', False):
            summary, details, notes = central_report(
                profile, daily_df, budget_df,
                materials_df=materials_df,
                settings_df=settings_df,
                vehicles=vehicles,
                base_salaries=base_salaries,
            )
        else:
            budgets = budget_values(budget_df)
            details = [Metrics(site, revenue=v[0], cost=v[1]) for site, v in budgets.items()]
            summary = total(details, display_name)
            notes = ['사후 실행예산 기준']

        summary = Metrics(
            display_name,
            revenue=summary.revenue,
            approved=summary.approved,
            pending=summary.pending,
            cost=summary.cost,
            fees=summary.fees,
        )
        return SiteReport(profile.profile_id, display_name, summary, tuple(details), tuple(notes),
                          is_current=False, stamp=now)
    except Exception as exc:
        return SiteReport(
            profile_id=profile.profile_id,
            display_name=display_name,
            summary=Metrics(display_name),
            details=(),
            notes=(f'{display_name} 조회 보류: {exc}',),
            error=str(exc),
            is_current=is_current,
            stamp=now,
        )


def all_profiles_report(app):
    """Automatically collect read-only reports for all registered switchable profiles."""
    from .. import site_profile as sp

    shared_path = _resolve_shared_inventory_path(app)
    profiles = list(sp.list_switchable_profiles())
    current = getattr(app, 'site_profile', None)
    if current is not None and all(p.profile_id != current.profile_id for p in profiles):
        profiles.insert(0, current)
    return [profile_report(prof, app=app, shared_db_path=shared_path) for prof in profiles]


HEADER = ('사업장ID', '사업장명', '집계시각', '사후매출', '승인검사비', '미청구후보', '사후원가', '기록검사비')


def write_snapshot(path, profile_id, row):
    if any(str(v).lstrip().startswith(('=', '+', '-', '@')) for v in (profile_id, row.name)):
        raise ValueError('사업장 ID와 이름의 첫 문자를 확인하세요.')
    with open(path, 'w', encoding='utf-8-sig', newline='') as stream:
        writer = csv.writer(stream)
        writer.writerow(HEADER)
        writer.writerow((profile_id, row.name, datetime.now().isoformat(timespec='seconds'),
                         row.revenue, row.approved, row.pending, row.cost, row.fees))


def read_snapshots(paths, local_id):
    reports = {}
    for path in paths:
        with open(path, encoding='utf-8-sig', newline='') as stream:
            reader = csv.reader(stream)
            if tuple(next(reader, ())) != HEADER:
                raise ValueError(f'{Path(path).name} · 경영 요약 CSV 형식이 다릅니다.')
            record = next(reader, [])
            if len(record) != len(HEADER) or next(reader, None) is not None:
                raise ValueError('사업장별 요약 한 행이 필요합니다.')
            key, name, stamp, *amounts = [item.strip() for item in record]
            if not key or not name or key.casefold() in {local_id.casefold(), *reports}:
                raise ValueError(f'사업장 ID 누락 또는 중복 · {key}')
            date = datetime.fromisoformat(stamp)
            reports[key.casefold()] = (Metrics(name, *(int(v) if v else None for v in amounts)), date)
    return reports
