"""Daily entry picker for active contracts of the selected SMB client."""
import tkinter as tk
from tkinter import messagebox, ttk

from site_apps.central.src.services.client_contract_store import load_client_contract_store
from site_apps.central.src.services.work_history_rates import _client_key, _client_matches


def matching_clients(clients, company):
    raw = " ".join(str(company or "").split()).casefold()
    key = _client_key(company)
    if not key:
        return []
    exact_raw = []
    exact_key = []
    alias_key = []
    for client in clients:
        name = client.get("name")
        if not _client_matches(name, key):
            continue
        if " ".join(str(name or "").split()).casefold() == raw:
            exact_raw.append(client)
        elif _client_key(name) == key:
            exact_key.append(client)
        else:
            alias_key.append(client)
    return [*exact_raw, *exact_key, *alias_key]


def daily_contracts(app):
    company = app.cb_daily_company.get()
    store = load_client_contract_store(app.site_profile)
    clients = matching_clients(store["clients"], company)
    if not clients:
        return []
    rank = {client["client_id"]: idx for idx, client in enumerate(clients)}
    day = app.ent_daily_date.get_date().isoformat()
    matched = [
        contract for contract in store["contracts"]
        if contract.get("client_id") in rank
        and (contract.get("start_date") or "0000") <= day <= (contract.get("end_date") or "9999")
    ]
    matched.sort(key=lambda contract: rank[contract["client_id"]])
    return matched


def show_contract_rates(app, apply_diameter_rate):
    parent = app.root
    company = app.cb_daily_company.get().strip()
    if not company:
        messagebox.showinfo("계약 단가", "시공사를 먼저 선택하세요.", parent=parent)
        return
    try:
        contracts = daily_contracts(app)
    except (OSError, ValueError, KeyError, TypeError) as err:
        messagebox.showerror("계약 단가 조회 오류", str(err), parent=parent)
        return
    method = app.cb_daily_test_method.get().strip().upper()
    options = [(contract, rate) for contract in contracts for rate in contract.get("rate_items", [])
               if rate.get("unit_price", 0) > 0
               and (not method or str(rate.get("method") or "").strip().upper() == method)]
    if not options:
        messagebox.showinfo("계약 단가", f"작업일에 유효한 {method + ' ' if method else ''}계약 단가가 없습니다.", parent=parent)
        return
    dialog = tk.Toplevel(parent)
    dialog.title(f"계약 단가 · {company}" + (f" · {method}" if method else ""))
    dialog.transient(parent)
    dialog.geometry("1040x520")
    dialog.minsize(820, 420)
    body = ttk.Frame(dialog, padding=10)
    body.pack(fill="both", expand=True)
    ttk.Label(body, text="품목과 규격을 확인하세요. 출장비는 방문당 한 번만 적용하세요.").pack(anchor="w")

    footer = ttk.Frame(body)
    footer.pack(side="bottom", fill="x")

    listing = ttk.Frame(body)
    listing.pack(fill="both", expand=True, pady=8)
    columns = ("계약명", "검사품명", "방법", "규격", "단위", "단가", "기본 출장비")
    tree = ttk.Treeview(listing, columns=columns, show="headings", selectmode="browse")
    for column, width in zip(columns, (200, 155, 60, 290, 55, 95, 95)):
        tree.heading(column, text=column)
        tree.column(column, width=width, stretch=column in ("계약명", "규격"))
    scroll = ttk.Scrollbar(listing, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=scroll.set)
    scroll.pack(side="right", fill="y")
    tree.pack(fill="both", expand=True)
    for index, (contract, rate) in enumerate(options):
        fee = contract.get("default_trip_fee") or 0
        tree.insert("", "end", iid=str(index), values=(
            contract.get("contract_name"), rate.get("name"), rate.get("method"), rate.get("spec"),
            rate.get("unit"), f'{rate["unit_price"]:,}', f"{fee:,}" if fee else "",
        ))
    detail = ttk.Label(footer, wraplength=980)
    detail.pack(anchor="w")
    include_trip = tk.BooleanVar(master=dialog, value=False)
    checkbox = ttk.Checkbutton(footer, text="이번 작업에 기본 출장비 적용", variable=include_trip, state="disabled")
    checkbox.pack(anchor="w", pady=4)
    actions = ttk.Frame(footer)
    actions.pack(fill="x")

    def selection_changed(_event=None):
        selected = tree.selection()
        include_trip.set(False)
        contract, rate = options[int(selected[0])] if selected else ({}, {})
        detail.configure(text=rate.get("spec", ""))
        checkbox.configure(state="normal" if (contract.get("default_trip_fee") or 0) > 0 else "disabled")

    def apply():
        selected = tree.selection()
        if not selected:
            messagebox.showinfo("계약 단가", "적용할 품목을 선택하세요.", parent=dialog)
            return
        contract, rate = options[int(selected[0])]
        app.cb_daily_test_method.set(rate.get("method", ""))
        app.cb_daily_test_method.event_generate("<<ComboboxSelected>>", when="now")
        app.cb_daily_unit.set(rate.get("unit", ""))
        fields = [(app.ent_daily_inspection_item, rate.get("name", "")),
                  (app.ent_daily_unit_price, f'{rate["unit_price"]:,}')]
        if include_trip.get():
            fields.append((app.ent_daily_travel_cost, f'{contract["default_trip_fee"]:,}'))
        for widget, value in fields:
            widget.delete(0, tk.END)
            widget.insert(0, value)
        app.update_daily_test_fee_calc()
        dialog.destroy()

    def open_diameter():
        dialog.destroy()
        apply_diameter_rate()

    tree.bind("<<TreeviewSelect>>", selection_changed)
    ttk.Button(actions, text="선택 품목 적용", command=apply).pack(side="right")
    ttk.Button(actions, text="취소", command=dialog.destroy).pack(side="right", padx=6)
    if any(str(rate.get("code", "")).startswith("UJOINT-D-") for _, rate in options):
        ttk.Button(actions, text="지름으로 조회…", command=open_diameter).pack(side="left")
    dialog.wait_visibility()
    dialog.grab_set()
