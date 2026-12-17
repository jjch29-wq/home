"""Offer to register manual rates after successful daily work persistence."""
from hashlib import sha256
from tkinter import messagebox, simpledialog

from site_apps.central.src.services.client_contract_store import load_client_contract_store, upsert_contract
from site_apps.central.src.services.work_history_rates import _client_key
from site_apps.central.src.views.daily_contract_rates import matching_clients


def _whole_won(value):
    try:
        amount = float(str(value or 0).replace(",", ""))
    except (ValueError, TypeError):
        return 0
    return int(amount) if amount.is_integer() and amount > 0 else 0


def _rate_key(rate):
    return tuple(" ".join(str(rate.get(field) or "").split()).casefold()
                 for field in ("name", "method", "unit", "spec"))


def new_rate_candidates(records, contracts):
    existing = {}
    base_prices = {}
    for contract in contracts:
        for rate in contract.get("rate_items", []):
            key = _rate_key(rate)
            price = _whole_won(rate.get("unit_price"))
            existing.setdefault(key, set()).add(price)
            base_prices.setdefault(key[:3], set()).add(price)
    proposed = []
    for record in records:
        rate = {
            "name": str(record.get("검사품명") or "").strip(),
            "method": str(record.get("검사방법") or "").strip().upper(),
            "unit": str(record.get("Unit") or "").strip(),
            "spec": str(record.get("관경(Inch)") or "").strip(),
            "unit_price": _whole_won(record.get("단가")),
            "contract_qty": 0,
        }
        if not all(rate[field] for field in ("name", "method", "unit", "unit_price")) or "," in rate["unit"]:
            continue
        key = _rate_key(rate)
        prices = existing.setdefault(key, set())
        price = rate["unit_price"]
        comparable = prices if key[3] else prices | base_prices.get(key[:3], set())
        if price in comparable:
            continue
        code_key = repr((key, price)).encode("utf-8")
        rate["code"] = "DAILY-" + sha256(code_key).hexdigest()[:16]
        proposed.append((rate, sorted(comparable - {0})))
        prices.add(price)
    return proposed


def offer_daily_contract_registration(app, records, *, company, day, trip_fee):
    profile = getattr(app, "site_profile", None)
    key = _client_key(company)
    if getattr(profile, "site_type", "") != "smb_general" or not key:
        return
    parent = app.root
    try:
        store = load_client_contract_store(profile)
        clients = matching_clients(store["clients"], company)
        if not clients:
            return
        client = clients[0]
        rank = {row["client_id"]: idx for idx, row in enumerate(clients)}
        day = day.isoformat()
        contracts = [
            row for row in store["contracts"] if row.get("client_id") in rank
            and (row.get("start_date") or "0000") <= day <= (row.get("end_date") or "9999")
        ]
        contracts.sort(key=lambda row: rank[row["client_id"]])
        candidates = new_rate_candidates(records, contracts)
        if not candidates:
            return
        target = None
        if len(contracts) == 1:
            target = contracts[0]
        elif contracts:
            choices = "\n".join(f'{index}. {row["contract_name"]} ({row.get("start_date") or "시작일 없음"})'
                                for index, row in enumerate(contracts, 1))
            selected = simpledialog.askinteger(
                "추가할 계약 선택", f"{company}의 계약 번호를 선택하세요.\n\n{choices}",
                minvalue=1, maxvalue=len(contracts), parent=parent,
            )
            if selected is None:
                return
            target = contracts[selected - 1]
        title = target["contract_name"] if target else f'{client["name"]} - 일일 작업 단가'
        rates = []
        for rate, prices in candidates:
            label = " / ".join(filter(None, (rate["name"], rate["method"], rate["unit"], rate["spec"])))
            price = rate["unit_price"]
            question = f"{label}\n입력 단가 {price:,}원"
            if prices:
                prior = ", ".join(f"{value:,}원" for value in prices)
                question += f"\n같은 조건에 등록된 단가: {prior}\n새 금액을 별도 단가 항목으로 추가할까요?"
            else:
                question += "\n계약 단가에 추가할까요?"
            heading = f"계약 단가 추가 · {title}" if target else f"신규 건별 계약 · {title}"
            if messagebox.askyesno(heading, question, parent=parent):
                rates.append(rate)
        if not rates:
            return
        payload = dict(target or {
            "client_id": client["client_id"], "contract_name": title,
            "contract_type": "per_job", "start_date": day,
        })
        payload["rate_items"] = [*payload.get("rate_items", []), *rates]
        fee = _whole_won(trip_fee)
        old_fee = payload.get("default_trip_fee") or 0
        if fee and fee != old_fee and messagebox.askyesno(
            "계약 기본 출장비 등록",
            f"기존 기본 출장비 {old_fee:,}원 → {fee:,}원\n이번 방문의 출장비를 계약 기본값으로 저장할까요?",
            default="no", parent=parent,
        ):
            payload["default_trip_fee"] = fee
        if load_client_contract_store(profile) != store:
            raise ValueError("확인하는 동안 계약 정보가 변경되었습니다. 거래처·계약 관리에서 다시 확인하세요.")
        upsert_contract(payload, profile=profile)
        messagebox.showinfo("계약 단가 등록 완료", f"{title}에 단가 {len(rates)}개를 추가했습니다.", parent=parent)
    except Exception as err:
        messagebox.showwarning("계약 단가 등록 확인", f"일일 작업은 저장되었습니다. 계약 단가 추가 중 오류가 발생했습니다.\n{err}", parent=parent)
        return
    tab = getattr(app, "tab_clients_contracts", None)
    if tab is not None:
        tab.after_idle(tab.refresh_all)
