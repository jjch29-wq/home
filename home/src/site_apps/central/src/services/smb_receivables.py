"""SMB receivables in the profile's version-checked client snapshot."""
from copy import deepcopy
from datetime import date
import re
from uuid import uuid4

from site_apps.central.src.services.client_contract_store import (
    load_client_contract_store, save_client_contract_store,
)


def won(value):
    raw = str(value).strip()
    if not re.fullmatch(r"(?:[0-9]+|[0-9]{1,3}(?:,[0-9]{3})+)", raw) or int(raw.replace(",", "")) <= 0:
        raise ValueError("금액은 1원 이상의 정수로 입력하세요.")
    return int(raw.replace(",", ""))


def _day(value):
    try:
        day = date.fromisoformat(value.strip()).isoformat()
        if day != value.strip():
            raise ValueError
        return day
    except (ValueError, AttributeError) as exc:
        raise ValueError("날짜를 YYYY-MM-DD 형식으로 확인하세요.") from exc


def totals(invoice):
    if invoice.get("void"):
        return 0, 0, 0
    paid = sum(p["amount"] for p in invoice["payments"] if not p.get("void"))
    return invoice["amount"], paid, invoice["amount"] - paid


def _validate(store):
    ids, numbers = set(), set()
    clients = {c["client_id"] for c in store["clients"]}
    invoices = store.get("receivables", [])
    if not isinstance(invoices, list):
        raise ValueError("청구 내역 형식 오류")
    for bill in invoices:
        if not isinstance(bill, dict) or not isinstance(bill.get("payments"), list):
            raise ValueError("청구 또는 입금 목록 형식 오류")
        ref = bill.get("number")
        cid = bill.get("client_id")
        if not isinstance(cid, str) or cid not in clients or not isinstance(ref, str) or not ref.strip():
            raise ValueError("거래처 또는 청구번호를 확인하세요.")
        key = (cid, ref.strip().casefold())
        if not bill.get("void"):
            if key in numbers:
                raise ValueError("같은 거래처에 이미 등록한 청구번호입니다.")
            numbers.add(key)
        for entry in [bill, *bill["payments"]]:
            if (not isinstance(entry, dict) or not isinstance(entry.get("id"), str)
                    or not entry["id"] or entry["id"] in ids
                    or type(entry.get("amount")) is not int or entry["amount"] <= 0
                    or type(entry.get("void", False)) is not bool
                    or not isinstance(entry.get("memo", ""), str)):
                raise ValueError("청구·입금 내역의 식별번호 또는 금액 오류")
            ids.add(entry["id"])
            if _day(entry.get("date")) != entry["date"]:
                raise ValueError("저장된 날짜 형식 오류")
        if bill.get("void") and any(not p.get("void") for p in bill["payments"]):
            raise ValueError("입금 내역을 먼저 취소하세요.")
        if totals(bill)[2] < 0:
            raise ValueError("입금액이 미수금을 초과합니다.")


class Ledger:
    def __init__(self, profile):
        if getattr(profile, "site_type", None) != "smb_general":
            raise ValueError("중소업체 프로필에서만 사용할 수 있습니다.")
        self.profile = profile
        self.reload()

    def reload(self):
        store = load_client_contract_store(self.profile, strict=True)
        _validate(store)
        self.store = store

    @property
    def invoices(self):
        return self.store.get("receivables", [])

    def balances(self):
        amounts = {}
        for bill in self.invoices:
            if not bill.get("void"):
                row = amounts.setdefault(bill["client_id"], [0, 0, 0])
                for i, value in enumerate(totals(bill)):
                    row[i] += value
        return amounts

    def _commit(self, store):
        _validate(store)
        save_client_contract_store(store, self.profile)
        self.store = store

    def issue(self, client_id, number, day, amount, memo=""):
        store = deepcopy(self.store)
        uid = uuid4().hex
        store.setdefault("receivables", []).append(dict(
            id=uid, client_id=client_id, number=number.strip(), date=_day(day),
            amount=won(amount), memo=memo.strip(), payments=[]))
        self._commit(store)
        return uid

    def _copy_invoice(self, uid):
        store = deepcopy(self.store)
        for bill in store.get("receivables", []):
            if bill["id"] == uid and not bill.get("void"):
                return store, bill
        raise ValueError("유효한 청구 건을 선택하세요.")

    def receive(self, uid, day, amount, memo=""):
        store, bill = self._copy_invoice(uid)
        payment_id = uuid4().hex
        bill["payments"].append(dict(id=payment_id, date=_day(day), amount=won(amount), memo=memo.strip()))
        self._commit(store)
        return payment_id

    def cancel(self, uid, payment_id=None):
        store, bill = self._copy_invoice(uid)
        if payment_id is None:
            bill["void"] = True
        else:
            payment = next((p for p in bill["payments"] if p["id"] == payment_id), None)
            if not payment or payment.get("void"):
                raise ValueError("유효한 입금 건을 선택하세요.")
            payment["void"] = True
        self._commit(store)
