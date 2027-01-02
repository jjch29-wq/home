"""Compare the design baseline with recorded, unapproved inspection quantities."""
import json
from hashlib import sha256
from datetime import date
from decimal import Decimal, DecimalException, InvalidOperation
from pathlib import Path
from tkinter import StringVar, Toplevel, filedialog, messagebox, ttk

from tkcalendar import DateEntry

from site_apps.central.src.power_inspection_log import catalog_path, inspection_scope, read_inspections
from site_apps.central.src.services.client_contract_store import load_client_contract_store
from site_apps.central.src.services.power_billing_claims import (
    append_claim, available_rows, build_claim, claim_candidates, contract_lines, decimal, export_claim, history_totals,
    other_claim_source_ids, read_claim_history, won,
)
from site_apps.central.src.site_profile import get_power_report_data_dir, get_profile_data_dir


METHODS = ("ECT", "UT", "MT", "PT")


def design_path(profile):
    return catalog_path(profile).with_name("inspection_design.json")


def compare_daily_inspections(design, dated_rows):
    from .power_inspection_log import settlement_hold
    index = {(scope, item["code"]): item for scope, section in design["sections"].items()
             for item in section["items"]}
    totals, linked, pending = {}, [], []
    for day, row in dated_rows:
        if row.get("status") in ("미시행", "제외"):
            continue
        conversion = row.get("conversion") or {}
        reference = row.get("design_ref") or conversion
        scope, code = inspection_scope(row), reference.get("code")
        item = index.get((scope, code))
        entry = dict(row, day=day, scope=scope or "", code=code or "")
        try:
            quantity = Decimal(str(row.get("settled", "")))
            if not quantity.is_finite() or quantity <= 0:
                raise InvalidOperation
        except InvalidOperation:
            quantity = None
        hold = settlement_hold(row)
        if hold:
            reason = hold
        elif not item or reference.get("scope") != scope:
            reason = "CC·설계 항목 연결 필요"
        elif row.get("method") != item["method"]:
            reason = "설계 검사방법과 다름"
        elif quantity is None:
            reason = "환산물량 확인 필요"
        elif row.get("settled_unit") != ("본" if item["group"] == "ECT" else "m"):
            reason = "설계 단위와 다름"
        elif not conversion and not str(row.get("correction", "")).strip():
            reason = "직접 입력한 환산 근거 필요"
        else:
            group = item["group"]
            totals[scope, group] = totals.get((scope, group), Decimal(0)) + quantity
            linked.append(dict(entry, group=group))
            continue
        pending.append(dict(entry, reason=reason))
    return totals, linked, pending


def load_dated_rows(folder, profile_id, end):
    rows = []
    for path in sorted(folder.glob("power_inspection_????-??-??.json")):
        day = date.fromisoformat(path.stem.removeprefix("power_inspection_"))
        if day <= end:
            rows.extend((day.isoformat(), row) for row in read_inspections(path, profile_id))
    return rows


def display_number(value):
    return f"{Decimal(str(value)):,.6f}".rstrip("0").rstrip(".")


def build_table(parent, columns, height, hierarchy_label=None):
    frame = ttk.Frame(parent)
    frame.pack(fill="both", expand=True)
    tree = ttk.Treeview(frame, columns=[key for key, _, _ in columns],
                        show="tree headings" if hierarchy_label else "headings",
                        selectmode="browse", height=height)
    if hierarchy_label:
        tree.heading("#0", text=hierarchy_label)
        tree.column("#0", width=340, minwidth=155, stretch=False)
    for key, label, width in columns:
        tree.heading(key, text=label)
        tree.column(key, width=width, minwidth=50, anchor="w" if key in {"item", "location", "reason"} else "center")
    vertical = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
    horizontal = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
    tree.grid(row=0, column=0, sticky="nsew")
    vertical.grid(row=0, column=1, sticky="ns")
    horizontal.grid(row=1, column=0, sticky="ew")
    frame.columnconfigure(0, weight=1)
    frame.rowconfigure(0, weight=1)
    return tree


def display_contract_lines(contract, sections):
    """Separate contractual item quantities from CC/method quantities."""
    index = {(scope, item["code"]): item for scope, section in sections.items() for item in section["items"]}
    groups, items = {}, {}
    for rate in contract.get("rate_items", ()):
        scope = rate.get("spec", "").strip().upper()
        method = rate.get("method", "").strip().upper()
        code = rate.get("code", "").strip().upper()
        item = index.get((scope, code))
        if item and method in (item["method"], item["group"]):
            group = item["group"]
        else:
            group = method
        if scope not in sections or group not in METHODS or (item and group != item["group"]):
            raise ValueError("계약 단가표의 CC·검사법·품목코드를 확인하세요.")
        if rate.get("unit", "").strip().lower() != ("본" if group == "ECT" else "m"):
            raise ValueError(f"{scope} {code} 계약 단위를 확인하세요.")
        if not decimal(rate.get("contract_qty")) or not decimal(rate.get("unit_price")):
            raise ValueError(f"{scope} {code} 계약수량과 단가를 확인하세요.")
        destination, key = (items, (scope, code)) if item else (groups, (scope, group))
        if key in destination:
            raise ValueError(f"{scope} {code} 계약 단가표 항목이 중복됩니다.")
        destination[key] = rate
    return groups, items


class PowerBillingView(ttk.Frame):
    def __init__(self, parent, profile):
        super().__init__(parent, padding=8)
        self.profile = profile
        try:
            self.design = json.loads(design_path(profile).read_text(encoding="utf-8"))
            self.folder = Path(get_profile_data_dir(profile))
            self.report_folder = get_power_report_data_dir(profile)
            from site_apps.central.src.services.power_closure_report import load_closures
            self.closures = load_closures(profile)
        except (OSError, ValueError, TypeError) as error:
            ttk.Label(self, text=f"설계 내역을 열 수 없습니다. {error}").pack(anchor="w")
            return

        toolbar = ttk.Frame(self)
        toolbar.pack(fill="x", pady=(0, 8))
        ttk.Label(toolbar, text="설계 대비 일보 실적").pack(side="left", padx=(0, 12))
        self.scope = ttk.Combobox(toolbar, state="readonly", width=9,
                                  values=("전체", *self.design["sections"]))
        self.scope.set("전체")
        self.scope.pack(side="left", padx=(0, 12))
        ttk.Label(toolbar, text="누계 기준일").pack(side="left", padx=(0, 4))
        self.cutoff = DateEntry(toolbar, date_pattern="yyyy-mm-dd", state="readonly", width=12)
        self.cutoff.pack(side="left")
        ttk.Button(toolbar, text="새로고침", command=self.refresh).pack(side="left", padx=6)
        ttk.Button(toolbar, text="기성 청구 회차", command=self.open_claims).pack(side="right")
        self.contract_choice = ttk.Combobox(toolbar, state="readonly", width=34)
        self.contract_choice.pack(side="right", padx=6)
        ttk.Label(toolbar, text="확정 계약").pack(side="right")
        self.contract_choice.bind("<<ComboboxSelected>>", self.refresh)
        self.message = StringVar(self)
        ttk.Label(self, textvariable=self.message).pack(anchor="w", pady=(0, 6))
        self.claim_message = StringVar(self)
        ttk.Label(self, textvariable=self.claim_message, wraplength=1300).pack(anchor="w", pady=(0, 6))
        self.closure_message = StringVar(self)
        if self.closures:
            ttk.Label(self, textvariable=self.closure_message, wraplength=1300).pack(anchor="w", pady=(0, 6))

        panes = ttk.PanedWindow(self, orient="vertical")
        panes.pack(fill="both", expand=True)
        upper = ttk.LabelFrame(panes, text="검사법·CC·품목별 수량과 금액 (부가세 별도)", padding=6)
        lower = ttk.LabelFrame(panes, text="검사일보 근거", padding=6)
        panes.add(upper, weight=1)
        panes.add(lower, weight=3)
        self.summary = build_table(upper, (
            ("unit", "단위", 55), ("plan", "설계량", 120),
            ("actual", "일보 환산누계", 105), ("closed", "준공 마감 수량", 122),
            ("closed_amount", "준공 공급가액", 125),
            ("estimate", "설계단가 예상액", 120),
            ("contract_qty", "계약수량", 96), ("price", "계약단가", 95),
            ("contract_amount", "계약금액", 105), ("work_left", "작업 잔량", 98),
            ("candidate", "금회 후보", 98), ("prior", "전회수량", 90),
            ("current", "금회 확정", 90), ("cumulative", "청구누계", 90),
            ("contract_left", "청구 잔량", 90), ("prior_amount", "전회금액", 100),
            ("current_amount", "금회금액", 100), ("cumulative_amount", "누계금액", 100),
            ("balance", "계약 잔액", 100),
        ), 7, hierarchy_label="검사법 / CC / 설계 품목")
        tabs = ttk.Notebook(lower)
        tabs.pack(fill="both", expand=True)
        source_page = ttk.Frame(tabs, padding=4)
        pending_page = ttk.Frame(tabs, padding=4)
        tabs.add(source_page, text="집계된 일보")
        tabs.add(pending_page, text="미분류·확인 필요")
        self.tabs = tabs
        self.pending_page = pending_page
        self.detail_message = StringVar(self)
        action_bar = ttk.Frame(source_page)
        action_bar.pack(fill="x", pady=(0, 4))
        ttk.Label(action_bar, textvariable=self.detail_message).pack(side="left")
        ttk.Button(action_bar, text="검사법 전체", command=self.clear_method).pack(side="right")
        detail_columns = (
            ("day", "검사일자", 95), ("scope", "CC", 55), ("code", "항목코드", 85),
            ("item", "검사항목", 245), ("method", "검사방법", 80), ("location", "검사 위치", 140),
            ("quantity", "실제 검사량", 105), ("settled", "환산물량", 105),
            ("status", "상태", 85), ("reason", "환산 근거", 220),
        )
        self.details = build_table(source_page, detail_columns, 10)
        ttk.Label(pending_page, text="비교 집계에서 제외된 일보입니다. CC 미지정 행은 ‘전체’에서 확인하세요.").pack(anchor="w", pady=(0, 4))
        self.unclassified = build_table(pending_page, detail_columns[:-1] + (("reason", "확인 사유", 180),), 10)
        self.scope.bind("<<ComboboxSelected>>", self.render)
        self.cutoff.bind("<<DateEntrySelected>>", self.refresh)
        self.summary.bind("<<TreeviewSelect>>", self.render_details)
        self.bind("<Map>", self.refresh, add="+")
        self.refresh()

    def refresh(self, _event=None):
        end = self.cutoff.get_date()
        try:
            from site_apps.central.src.services.power_closure_report import load_closures
            self.closures = load_closures(self.profile)
            rows = load_dated_rows(self.report_folder, self.profile.profile_id, end)
            store = load_client_contract_store(self.profile, strict=True)
            self.clients = {item["client_id"]: item for item in store["clients"]}
            self.contracts = {
                f"{item['contract_name']} [{item['contract_id']}]": item for item in store["contracts"]
                if item.get("contract_type") == "annual_unit"
            }
            selected = self.contract_choice.get()
            self.contract_choice["values"] = tuple(self.contracts)
            self.contract_choice.set(selected if selected in self.contracts else next(iter(self.contracts), ""))
            from .services.power_billing_claims import contract_covers
            contract = self.contracts.get(self.contract_choice.get())
            included = [(day, row) for day, row in rows if not contract or contract_covers(contract, day)]
            self.totals, self.linked, self.pending = compare_daily_inspections(self.design, included)
        except (OSError, ValueError, TypeError, KeyError) as error:
            self.totals, self.linked, self.pending = {}, [], []
            self.load_failed = True
            for tree in (self.summary, self.details, self.unclassified):
                tree.delete(*tree.get_children())
            self.message.set(f"일보 조회 오류 · {error}")
            self.claim_message.set("")
            return
        self.load_failed = False
        excluded = len(rows) - len(included)
        note = f" · 계약기간 외 {excluded}건 제외" if excluded else ""
        self.message.set(f"{end.isoformat()}까지 저장된 검사일보 · 설계 기준 {self.design['source']}{note}")
        self.render()

    def render(self, _event=None):
        if self.load_failed:
            return
        scope = self.scope.get()
        closed_scopes = self.closed_scopes()
        applicable = [(cc, record) for cc, record in self.closures.items()
                      if cc in closed_scopes and (scope == "전체" or cc == scope)]
        self.closure_message.set("\n".join(
            f"{cc} 준공 마감 ({record['inspection_date']}) · 보고서 금회지불액 "
            f"{record['supply']:,}원 + 부가세 {record['vat']:,}원 = {record['total']:,}원\n"
            f"근거 {record['source']}" + (f"\n{record['quantity_note']}" if record.get("quantity_note") else "")
            for cc, record in applicable
        ))
        quantities = self.design["totals"] if scope == "전체" else self.design["sections"][scope]["qty"]
        contract = self.contracts.get(self.contract_choice.get())
        rates, item_rates, last = {}, {}, None
        candidate_groups, candidate_items = {}, {}
        if contract:
            try:
                rates, item_rates = display_contract_lines(contract, self.design["sections"])
                end = self.cutoff.get_date().isoformat()
                path = self.claim_path(contract)
                history = read_claim_history(path)
                last = next((row for row in reversed(history)
                             if row["cutoff"] <= end), None)
                if rates and not item_rates and (not history or end >= history[-1]["cutoff"]):
                    prior_quantities, _, billed = history_totals(history)
                    if not set(prior_quantities).difference(rates):
                        other_sources = other_claim_source_ids(path)
                        eligible = available_rows((row for row in self.linked if row["scope"] not in closed_scopes
                                                   and row.get("id") not in other_sources), billed)
                        candidate_groups, candidate_items = claim_candidates(rates, prior_quantities, eligible)
                if last:
                    self.claim_message.set(f"{last['round_no']}회 확정 · 전체 공급가액 {last['supply']:,}원 · "
                                           f"공제료 {last['insurance']:,}원 · 기타경비 {last['expense']:,}원 · "
                                           f"부가세 {last['vat']:,}원 · 총 청구액 {last['total']:,}원")
                elif item_rates:
                    self.claim_message.set("등록된 품목별 계약수량·금액을 표시합니다. 회차 청구는 CC·검사법 집계 계약을 사용하세요.")
                elif rates:
                    self.claim_message.set("기성 청구 회차에서 금회 승인량을 입력하고 확정하세요.")
                else:
                    self.claim_message.set("선택한 계약의 확정 수량과 단가를 등록하세요.")
            except (OSError, ValueError, DecimalException, KeyError) as error:
                self.claim_message.set(str(error))
                rates, item_rates = {}, {}
        else:
            self.claim_message.set("설계단가 예상액을 조회할 수 있습니다. 정식 청구에는 거래처·계약 관리의 CC별 확정 단가표가 필요합니다.")
        sections = self.design["sections"]
        targeted = tuple(sections) if scope == "전체" else (scope,)
        def closed_quantity(ccs, method):
            values = [decimal(self.closures[cc]["quantities"][method]) for cc in ccs
                      if cc in closed_scopes and method in self.closures[cc].get("quantities", {})]
            return sum(values, Decimal(0)) if values else None

        item_totals = {}
        for row in self.linked:
            key = (row["scope"], row["code"])
            item_totals[key] = item_totals.get(key, Decimal(0)) + decimal(row["settled"])

        def matching_rates(cc, method):
            if (cc, method) in rates:
                return [rates[cc, method]]
            return [item_rates[cc, item["code"]] for item in sections[cc]["items"]
                    if item["group"] == method and (cc, item["code"]) in item_rates]

        def covered_actual(cc, method):
            if (cc, method) in rates:
                return self.totals.get((cc, method), Decimal(0))
            return sum((item_totals.get((cc, item["code"]), Decimal(0)) for item in sections[cc]["items"]
                        if item["group"] == method and (cc, item["code"]) in item_rates), Decimal(0))

        def candidate_for(ccs, method):
            values = [candidate_groups[cc, method] for cc in ccs if (cc, method) in candidate_groups]
            return sum(values, Decimal(0)) if values else None

        open_rows = {iid for iid in getattr(self, "summary_filters", {}) if self.summary.exists(iid)
                     and self.summary.item(iid, "open")}
        previous_selection = self.summary.selection()
        self.summary.delete(*self.summary.get_children())
        self.summary_filters = {}

        def insert(parent, iid, label, method, cc, code, plan, actual, matching, selected, claims_supported,
                   work_actual, candidate, closed_qty=Decimal(0), closed_budget=0, completed_qty=None):
            self.summary_filters[iid] = (method, cc, code)
            estimate = won(actual * decimal(self.design["rates"][method]))
            amounts = ("—",) * 11
            work_left = "—"
            if matching:
                contract_qty = sum(decimal(item["contract_qty"]) for item in matching)
                prices = {decimal(item["unit_price"]) for item in matching}
                budget = sum(won(decimal(item["contract_qty"]) * decimal(item["unit_price"])) for item in matching)
                amounts = (display_number(contract_qty),
                           display_number(next(iter(prices))) if len(prices) == 1 else "품목별 상이",
                           f"{budget:,}", *("—",) * 8)
                work_left = display_number(contract_qty - closed_qty - work_actual)
            if matching and claims_supported:
                prev_qty = sum((decimal(row["previous_qty"]) for row in selected), Decimal(0))
                qty = sum((decimal(row["quantity"]) for row in selected), Decimal(0))
                prev_amount = sum(row["previous_amount"] for row in selected)
                amount = sum(row["amount"] for row in selected)
                amounts = (*amounts[:3], display_number(prev_qty), display_number(qty), display_number(prev_qty + qty),
                           display_number(contract_qty - closed_qty - prev_qty - qty), f"{prev_amount:,}", f"{amount:,}",
                           f"{prev_amount + amount:,}", f"{budget - closed_budget - prev_amount - amount:,}")
            if cc in closed_scopes:
                work_left = "마감"
                candidate = None
                amounts = (*amounts[:6], "마감", *amounts[7:])
            self.summary.insert(parent, "end", iid=iid, text=label, open=iid in open_rows, values=(
                "본" if method == "ECT" else "m", display_number(plan), display_number(actual),
                "—" if completed_qty is None else display_number(completed_qty), "—", f"{estimate:,}",
                *amounts[:3], work_left, "—" if candidate is None else display_number(candidate), *amounts[3:],
            ))

        for method in METHODS:
            matched_ccs = [cc for cc in targeted if matching_rates(cc, method)]
            retired_rates = [rate for cc in matched_ccs if cc in closed_scopes for rate in matching_rates(cc, method)]
            selected = [row for row in (last or {}).get("lines", ())
                        if row["method"] == method and row["scope"] in targeted]
            open_selected = [row for row in selected if row["scope"] not in closed_scopes]
            insert("", method, "UT(PAUT 포함)" if method == "UT" else method, method,
                   "" if scope == "전체" else scope, "", quantities[method],
                   sum((self.totals.get((cc, method), Decimal(0)) for cc in targeted), Decimal(0)),
                   [rate for cc in targeted for rate in matching_rates(cc, method)], open_selected,
                   all((cc, method) in rates for cc in matched_ccs),
                   sum((covered_actual(cc, method) for cc in matched_ccs if cc not in closed_scopes), Decimal(0)),
                   candidate_for(targeted, method),
                   sum((decimal(rate["contract_qty"]) for rate in retired_rates), Decimal(0)),
                   sum(won(decimal(rate["contract_qty"]) * decimal(rate["unit_price"])) for rate in retired_rates),
                   completed_qty=closed_quantity(targeted, method))
            for cc in targeted:
                parent = method
                if scope == "전체":
                    parent = f"{method}:{cc}"
                    insert(method, parent, f"{cc} {method}", method, cc, "", sections[cc]["qty"][method],
                           self.totals.get((cc, method), Decimal(0)), matching_rates(cc, method),
                           [row for row in selected if row["scope"] == cc], (cc, method) in rates,
                           covered_actual(cc, method), candidate_for((cc,), method),
                           completed_qty=closed_quantity((cc,), method))
                for item in sections[cc]["items"]:
                    if item["group"] != method:
                        continue
                    code = item["code"]
                    rate = item_rates.get((cc, code))
                    actual = item_totals.get((cc, code), Decimal(0))
                    candidate = candidate_items.get((cc, code), Decimal(0)) if (cc, method) in candidate_groups else None
                    insert(parent, f"{method}:{cc}:{code}", f"{code} · {item['name']}", method, cc, code,
                           item["qty"], actual, [rate] if rate else (), (), False, actual, candidate)
        for cc, record in applicable:
            iid = f"closeout:{cc}"
            self.summary_filters[iid] = ("", cc, "")
            self.summary.insert("", "end", iid=iid, text=f"{cc} 준공 정산 합계")
            self.summary.set(iid, "closed_amount", f"{record['supply']:,}")
        if previous_selection and self.summary.exists(previous_selection[0]):
            self.summary.selection_set(previous_selection[0])
        self.render_details()

    def closed_scopes(self):
        contract = self.contracts.get(self.contract_choice.get())
        if not contract:
            return set(self.closures)
        name = contract.get("contract_name", "")
        return {cc for cc, record in self.closures.items() if record["contract_no"] in name}

    def claim_path(self, contract):
        key = sha256(contract["contract_id"].encode("utf-8")).hexdigest()
        return self.folder / f"power_claims_{key}.json"

    def save_claim_excel(self, claim, parent):
        path = filedialog.asksaveasfilename(parent=parent, defaultextension=".xlsx",
                                           initialfile=f"{self.profile.display_name}_{claim['round_no']}회_기성청구서.xlsx",
                                           filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        try:
            export_claim(claim, path)
        except (OSError, ValueError, DecimalException) as error:
            messagebox.showerror("기성청구서 출력", str(error), parent=parent)
            return
        messagebox.showinfo("기성청구서 출력", f"{claim['round_no']}회 청구서를 저장했습니다.", parent=parent)

    def open_claims(self):
        if self.load_failed:
            messagebox.showwarning("기성 청구", "일보 조회 오류를 해결한 뒤 다시 열어 주세요.", parent=self)
            return
        contract = self.contracts.get(self.contract_choice.get())
        if not contract:
            messagebox.showwarning("기성 청구", "거래처·계약 관리에서 확정 연간 단가계약을 등록하세요.", parent=self)
            return
        client = self.clients.get(contract["client_id"])
        if not client:
            messagebox.showwarning("기성 청구", "계약의 발주처 정보를 확인해 주세요.", parent=self)
            return
        path = self.claim_path(contract)
        cutoff = self.cutoff.get_date()
        try:
            history = read_claim_history(path)
            rates = contract_lines(contract, self.design["sections"])
            initial_closures = self.closures.copy()
            closed_scopes = self.closed_scopes()
            active_rates = {key: rate for key, rate in rates.items()
                            if key[0] not in closed_scopes and self.scope.get() not in closed_scopes}
            quantities, amounts, billed = history_totals(history)
            other_sources = other_claim_source_ids(path)
            eligible = available_rows((row for row in self.linked if row["scope"] not in closed_scopes
                                       and row.get("id") not in other_sources), billed)
            candidates, _ = claim_candidates(active_rates, quantities, eligible)
            past_cutoff = bool(history and cutoff.isoformat() < history[-1]["cutoff"])
        except (OSError, ValueError, KeyError, DecimalException) as error:
            messagebox.showwarning("기성 청구", str(error), parent=self)
            return

        window = Toplevel(self)
        window.title(f"기성 청구 {len(history) + 1}회 · {cutoff.isoformat()} 기준")
        window.transient(self.winfo_toplevel())
        window.grab_set()
        frame = ttk.Frame(window, padding=12)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text=f"{client['name']} · {contract['contract_name']}").pack(anchor="w")
        if self.scope.get() in closed_scopes:
            instructions = "선택한 CC는 준공 마감되었습니다. 보관된 회차를 조회할 수 있습니다."
        elif past_cutoff:
            instructions = "이 기준일은 최근 확정 회차보다 앞섭니다. 보관된 회차만 출력할 수 있습니다."
        else:
            instructions = "완료된 미청구 일보에서 금회 후보를 채웠습니다. 승인량을 확인·조정한 뒤 확정하세요."
        ttk.Label(frame, text=instructions).pack(anchor="w", pady=4)
        if closed_scopes:
            ttk.Label(frame, text=f"{', '.join(sorted(closed_scopes))} 준공 마감 · 금회 청구 제외").pack(anchor="w")
        if history:
            archive = ttk.Frame(frame)
            archive.pack(fill="x", pady=(0, 6))
            choices = {f"{row['round_no']}회 · {row['cutoff']}": row for row in history}
            combo = ttk.Combobox(archive, values=tuple(choices), state="readonly", width=22)
            combo.set(next(reversed(choices)))
            combo.pack(side="left")
            ttk.Button(archive, text="확정 회차 엑셀 출력",
                       command=lambda: self.save_claim_excel(choices[combo.get()], window)).pack(side="left", padx=6)
        grid = ttk.Frame(frame)
        grid.pack(fill="both", expand=True, pady=4)
        labels = ("CC", "검사법", "단위", "계약수량", "단가(원)", "전회누계", "전회금액", "미청구 일보", "금회 승인·청구")
        for col, label in enumerate(labels):
            ttk.Label(grid, text=label).grid(row=0, column=col, padx=5)
        inputs = {}
        for index, (key, rate) in enumerate(sorted(active_rates.items()), 1):
            scope, method = key
            available = sum((qty for _, qty in eligible.get(key, ())), Decimal(0))
            values = (scope, method, rate["unit"], display_number(rate["contract_qty"]),
                      f"{rate['unit_price']:,}", display_number(quantities.get(key, 0)),
                      f"{amounts.get(key, 0):,}", display_number(available))
            for col, value in enumerate(values):
                ttk.Label(grid, text=value).grid(row=index, column=col, padx=5, pady=2, sticky="e")
            proposed = Decimal(0) if past_cutoff else candidates[key]
            inputs[key] = StringVar(window, value=format(proposed, "f") if proposed else "")
            ttk.Entry(grid, textvariable=inputs[key], width=14).grid(row=index, column=8, padx=5, pady=2)
        extras = ttk.Frame(frame)
        extras.pack(fill="x", pady=4)
        insurance, expense = StringVar(window), StringVar(window)
        for label, var in (("금회 공제료", insurance), ("금회 기타경비", expense)):
            ttk.Label(extras, text=label).pack(side="left", padx=(0, 4))
            ttk.Entry(extras, textvariable=var, width=12).pack(side="left", padx=(0, 12))
        preview_text = StringVar(window)
        ttk.Label(frame, textvariable=preview_text, wraplength=760).pack(anchor="w", pady=6)

        def preview():
            try:
                latest_rows = load_dated_rows(self.report_folder, self.profile.profile_id, cutoff)
                _, linked, _ = compare_daily_inspections(self.design, latest_rows)
                linked = [row for row in linked if row["scope"] not in closed_scopes]
                current_store = load_client_contract_store(self.profile, strict=True)
                if contract not in current_store["contracts"] or client not in current_store["clients"]:
                    raise ValueError("거래처 또는 계약 정보가 변경되었습니다. 다시 조회해 주세요.")
                claim = build_claim(contract, client, self.design["sections"], history, linked,
                                    {key: var.get() for key, var in inputs.items()}, cutoff.isoformat(),
                                    insurance.get(), expense.get(), other_contract_sources=other_claim_source_ids(path),
                                    closed_scopes=closed_scopes)
            except (OSError, ValueError, KeyError, DecimalException) as error:
                preview_text.set(f"입력 확인 · {error}")
                return None
            methods = []
            for method in METHODS:
                active = [row for row in claim["lines"] if row["method"] == method and decimal(row["quantity"])]
                if active:
                    qty = sum(decimal(row["quantity"]) for row in active)
                    methods.append(f"{method} {display_number(qty)} {active[0]['unit']} / {sum(row['amount'] for row in active):,}원")
            preview_text.set(
                " · ".join(methods) + f"\n공급가액 {claim['supply']:,}원 · 부가세 {claim['vat']:,}원 · 총 청구액 {claim['total']:,}원"
            )
            return claim

        def finalize():
            claim = preview()
            if not claim or not messagebox.askyesno(
                "기성 회차 확정", f"{claim['round_no']}회 · 합계 {claim['total']:,}원\n"
                "이 회차를 확정해 다음 회차의 전회누계에 반영할까요?", parent=window
            ):
                return
            try:
                def recheck():
                    from .services.power_closure_report import load_closures
                    if load_closures(self.profile) != initial_closures:
                        raise ValueError("준공 마감 상태가 변경되었습니다. 다시 조회해 주세요.")
                    return preview()
                append_claim(path, history, claim, recheck=recheck)
            except (OSError, ValueError) as error:
                messagebox.showerror("기성 회차 저장", str(error), parent=window)
                return
            window.destroy()
            self.refresh()
            self.save_claim_excel(claim, self)

        controls = ttk.Frame(frame)
        controls.pack(fill="x")
        if not past_cutoff and active_rates:
            ttk.Button(controls, text="금회 금액 계산", command=preview).pack(side="left", padx=(0, 6))
            ttk.Button(controls, text="회차 확정 후 엑셀 출력", command=finalize).pack(side="left")
        ttk.Button(controls, text="닫기", command=window.destroy).pack(side="right")

    def clear_method(self):
        selection = self.summary.selection()
        if selection:
            self.summary.selection_remove(*selection)

    def render_details(self, _event=None):
        selected = self.summary.selection()
        scope = self.scope.get()
        method, cc, code = self.summary_filters.get(selected[0], ("", "", "")) if selected else ("", "", "")
        scope = cc or scope
        linked = [row for row in self.linked if (scope == "전체" or row["scope"] == scope)
                  and (not method or row["group"] == method) and (not code or row["code"] == code)]
        pending = [row for row in self.pending if scope == "전체" or row["scope"] == scope]
        self.detail_message.set(f"{scope} · {code or method or '검사법 전체'} · {len(linked)}건")
        self.tabs.tab(self.pending_page, text=f"미분류·확인 필요 ({len(pending)})")
        for tree, rows in ((self.details, linked), (self.unclassified, pending)):
            tree.delete(*tree.get_children())
            for row in rows:
                tree.insert("", "end", values=(
                    row["day"], row["scope"], row["code"], row.get("item", ""), row.get("method", ""),
                    row.get("location", ""), f"{row.get('quantity', '')} {row.get('unit', '')}".strip(),
                    f"{row.get('settled', '')} {row.get('settled_unit', '')}".strip(),
                    row.get("status", ""), row.get("reason", row.get("correction", "")),
                ))
