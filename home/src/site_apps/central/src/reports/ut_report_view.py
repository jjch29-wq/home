"""UT report workspace shared by supported profiles."""
from datetime import date
from pathlib import Path
import re
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
from zipfile import BadZipFile

from site_apps.central.src.reports.ndt_history_import import SMB_RESULT_FIELDS, select_history_rows, smb_history_preview_row
from site_apps.central.src.services.report_catalog_service import _extract_standard_from_text, load_report_catalog
from site_apps.central.src.services.template_library import resolve_template_for_client_name
from site_apps.central.src.services.ut_report_service import (
    UT_COVER_FIELDS, UT_DETAIL_FIELDS, prepare_ut_history_report, validate_ut_template, write_ut_report,
)
from site_apps.central.src.site_profile import get_active_profile, get_power_report_data_dir


def power_ut_history(profile, day, code):
    from site_apps.central.src.power_inspection_log import inspection_scope, read_inspections
    from site_apps.central.src.services.power_closure_report import enabled

    if not enabled(profile):
        return []
    path = get_power_report_data_dir(profile) / f"power_inspection_{day.isoformat()}.json"
    incoming = []
    for row in read_inspections(path, profile.profile_id):
        if row.get("method") != "UT" or row.get("status") != "검사완료":
            continue
        scope = inspection_scope(row)
        location = row.get("location", "")
        conversion = row.get("conversion") or {}
        note = [value for value in (scope, location, f"{row.get('quantity', '')} {row.get('unit', '')}".strip(),
                                   f"환산 {row['settled']} {row.get('settled_unit', '')}" if row.get("settled") else "",
                                   conversion.get("note", "")) if value]
        incoming.append({
            "_source_id": f"{profile.profile_id}:{day.isoformat()}:{row['id']}",
            "Date": day.isoformat(), "검사방법": "UT", "품명": row.get("item", ""),
            "Joint No.": " · ".join(value for value in (scope, location) if value),
            "규격": code, "결과": row.get("result", ""), "구간정보": " / ".join(note),
            "_source_project": profile.display_name,
        })
    return incoming


def _make_table(parent, labels, *, selectmode="none", widths=None):
    frame = ttk.Frame(parent)
    frame.pack(fill="both", expand=True)
    table = ttk.Treeview(frame, columns=list(labels), show="headings", selectmode=selectmode)
    for key, name in labels.items():
        table.heading(key, text=name)
        table.column(key, width=(widths or {}).get(key, 105), stretch=False)
    vertical = ttk.Scrollbar(frame, orient="vertical", command=table.yview)
    horizontal = ttk.Scrollbar(frame, orient="horizontal", command=table.xview)
    table.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
    frame.rowconfigure(0, weight=1)
    frame.columnconfigure(0, weight=1)
    table.grid(row=0, column=0, sticky="nsew")
    vertical.grid(row=0, column=1, sticky="ns")
    horizontal.grid(row=1, column=0, sticky="ew")
    return table


def _entry_fields(panel, names):
    panel.columnconfigure(1, weight=1)
    fields = {}
    for row, label in enumerate(names):
        var = tk.StringVar(master=panel)
        ttk.Label(panel, text=label, font=("Malgun Gothic", 9)).grid(
            row=row, column=0, padx=(0, 8), pady=2, sticky="e",
        )
        entry = ttk.Entry(panel, textvariable=var, font=("Arial", 9))
        entry.grid(row=row, column=1, pady=2, sticky="ew")
        fields[label] = (var, entry)
    return fields


def build_ut_report_tab(app, parent):
    profile = get_active_profile()
    from site_apps.central.src.services.power_closure_report import enabled
    power_mode = enabled(profile)
    catalog = load_report_catalog(profile)
    rows = []
    seen = set()
    manual_template = None
    catalog_item = None
    autofilled = {}
    status = tk.StringVar(master=parent, value="일보 NDT에서 저장된 UT 검사 행을 불러오세요.")
    template_value = tk.StringVar(master=parent, value="선택한 일보의 적용규격에 따라 자동 선택")
    catalog_text = tk.StringVar(master=parent)
    detail_caption = tk.StringVar(master=parent, value="데이터 미리보기에서 편집할 검사 행 하나를 선택하세요.")

    container = tk.Frame(parent, background="#f9fafb")
    container.pack(fill="both", expand=True)
    panes = tk.PanedWindow(
        container, orient="horizontal", background="#d1d5db",
        sashwidth=6, sashpad=0, sashrelief="raised", borderwidth=0,
    )
    panes.pack(fill="both", expand=True)
    app.ut_paned = panes
    left = tk.Frame(panes, background="#f9fafb", borderwidth=0)
    main = ttk.Frame(panes, padding=(4, 4, 6, 8))
    panes.add(left, width=425)
    panes.add(main, stretch="always")
    app._add_sidebar_toggle(panes, left, mode="UT")
    app._bind_report_paned(panes, "UT", default_ratio=0.28)
    sidebar = app._create_scrollable_sidebar(left)
    app._create_report_sidebar_header(left, sidebar, "UT 성적서 관리")

    files = ttk.LabelFrame(sidebar, text=" 데이터 및 양식 (Data) ", padding=10)
    files.pack(fill="x", pady=(0, 10))
    ttk.Label(files, text="UT 양식:", font=("Malgun Gothic", 8)).grid(row=0, column=0, sticky="e", padx=2, pady=2)
    ttk.Entry(files, textvariable=template_value, state="readonly", font=("Arial", 9), width=1).grid(
        row=0, column=1, sticky="ew", padx=2, pady=2,
    )
    files.columnconfigure(1, weight=1)
    ttk.Label(files, textvariable=catalog_text, wraplength=275).grid(
        row=2, column=0, columnspan=3, sticky="w", pady=(4, 0),
    )

    settings = ttk.LabelFrame(sidebar, text=" 성적서 설정 ", padding=2)
    settings.pack(fill="both", expand=True, pady=(0, 10))
    settings_tabs = ttk.Notebook(settings)
    settings_tabs.pack(fill="both", expand=True)
    cover = ttk.Frame(settings_tabs, padding=5)
    details = ttk.Frame(settings_tabs, padding=5)
    equipment = ttk.Frame(settings_tabs, padding=5)
    settings_tabs.add(cover, text="갑지")
    settings_tabs.add(details, text="을지")
    settings_tabs.add(equipment, text="장비/설정")
    cover_fields = _entry_fields(cover, (
        "발주처", "공사명", "보고서 번호", "품명", "재질", "도면/제작번호", "두께", "검사일자", "계약번호",
    ))
    equip_fields = _entry_fields(equipment, ("시험장비", "장비 일련번호", "표면상태", "용접방법"))
    ttk.Label(details, textvariable=detail_caption, wraplength=280).pack(anchor="w", pady=(0, 7))
    detail_panel = ttk.Frame(details)
    detail_panel.pack(fill="x")
    detail_fields = _entry_fields(detail_panel, UT_DETAIL_FIELDS)

    tools = ttk.Frame(main)
    tools.pack(fill="x", pady=(0, 8))
    preview = ttk.Notebook(main)
    preview.pack(fill="both", expand=True)
    data_view = ttk.Frame(preview, padding=4)
    cover_view = ttk.Frame(preview, padding=4)
    detail_view = ttk.Frame(preview, padding=4)
    preview.add(data_view, text="데이터 미리보기")
    preview.add(cover_view, text="갑지 미리보기")
    preview.add(detail_view, text="을지 미리보기")
    tree = _make_table(
        data_view, {key: label for key, label, _ in SMB_RESULT_FIELDS}, selectmode="extended",
        widths={"Code": 220, "TestItem": 160, "Joint": 145, "Remarks": 210, "Quantity": 60},
    )
    cover_tree = _make_table(cover_view, {"field": "항목", "value": "출력값"}, widths={"field": 175, "value": 480})
    result_labels = ("확인번호", "합", "불", *UT_DETAIL_FIELDS, "비고")
    result_tree = _make_table(
        detail_view, {label: label for label in result_labels},
        widths={"확인번호": 145, "합": 50, "불": 50, "위치 X / 소견": 145, "비고": 230},
    )
    ttk.Label(main, textvariable=status, padding=(2, 6)).pack(fill="x")

    def selected_indices():
        return sorted(map(int, tree.selection()))

    def prepare():
        values = {name: var.get().strip() for name, (var, _) in {**cover_fields, **equip_fields}.items()}
        return prepare_ut_history_report(
            [rows[i] for i in selected_indices()], catalog, values, selected_item=catalog_item,
        )

    def catalog_matches_selected(item):
        for index in selected_indices():
            row = rows[index]
            for key, catalog_key in (("업체", "client"), ("품명", "item_name")):
                value = str(row.get(key) or "").strip().casefold()
                if value and value != str(item.get(catalog_key) or "").strip().casefold():
                    return False
            code = _extract_standard_from_text(row.get("규격"))
            item_code = str(item.get("standard") or "").strip().upper()
            if code and item_code and code != item_code:
                return False
        return True

    def clear_catalog_values():
        nonlocal catalog_item
        catalog_item = None
        for key, value in autofilled.items():
            var = cover_fields[key][0]
            if var.get() == value:
                var.set("")
        autofilled.clear()
        catalog_text.set("")

    def apply_catalog_item(item):
        nonlocal catalog_item
        if not catalog_matches_selected(item):
            messagebox.showwarning("UT 품목 확인", "선택한 일보 행과 업체·품명·적용 코드가 맞는 항목을 골라 주세요.", parent=parent)
            return False
        clear_catalog_values()
        catalog_item = item
        for label, key in (
            ("발주처", "customer"), ("공사명", "project_name"), ("품명", "item_name"),
            ("재질", "material"), ("도면/제작번호", "dwg_no"), ("두께", "thickness"),
            ("보고서 번호", "report_prefix"),
        ):
            value = str(item.get(key) or "").strip()
            var = cover_fields[label][0]
            if value and not var.get().strip():
                var.set(value)
                autofilled[label] = value
        catalog_text.set(f"{item.get('client') or ''} · {item.get('code_detail') or item.get('standard') or '코드 미확인'}")
        update_previews()
        settings_tabs.select(cover)
        preview.select(cover_view)
        return True

    def pick_catalog_item():
        companies = {str(rows[i].get("업체") or "").strip() for i in selected_indices()}
        companies.discard("")
        app._open_catalog_autofill_dialog(
            "UT", on_select=apply_catalog_item,
            client=next(iter(companies)) if len(companies) == 1 else "",
            allow_other_methods=False,
        )

    def template_path(report):
        if manual_template:
            return manual_template
        template = resolve_template_for_client_name("UT", report["client"], code=report["code"], profile=profile)
        return template["path"] if template else None

    def update_previews():
        for table in (cover_tree, result_tree):
            table.delete(*table.get_children())
        generate.configure(state="disabled")
        if not selected_indices():
            if catalog_item:
                path = template_path({"client": catalog_item.get("client", ""), "code": catalog_item.get("standard", "")})
                template_value.set(path or "선택한 품목의 등록 UT 양식이 없습니다.")
                values = {key: var.get().strip() for key, (var, _) in {**cover_fields, **equip_fields}.items()}
                values["적용규격 / 절차서 / 개정"] = catalog_item.get("code_detail") or catalog_item.get("standard") or ""
                for field in UT_COVER_FIELDS:
                    cover_tree.insert("", "end", values=(field, values.get(field, "")))
            else:
                template_value.set(manual_template or "선택한 일보의 적용규격에 따라 자동 선택")
            status.set(f"불러온 UT 검사 행 {len(rows)}개 · 출력할 행을 선택하세요.")
            return
        try:
            report = prepare()
        except ValueError as exc:
            status.set(str(exc))
            template_value.set(manual_template or "양식 미선택")
            return
        path = template_path(report)
        template_value.set(path or f"UT / {report['code']} 등록 양식 없음")
        for field in UT_COVER_FIELDS:
            cover_tree.insert("", "end", values=(field, report["cover"][field]))
        for item in report["rows"]:
            result_tree.insert("", "end", values=tuple(item.get(label, "") for label in result_labels))
        if path:
            generate.configure(state="normal")
            status.set(f"UT / {report['code']} · 출력 선택 {len(report['rows'])}행 · 입력란은 출력 전에 확인하세요.")
        else:
            status.set(f"UT / {report['code']} 양식이 없습니다. 양식을 선택하거나 거래처·계약 관리에서 등록하세요.")

    def refresh_selection(_event=None):
        indices = selected_indices()
        if catalog_item and not catalog_matches_selected(catalog_item):
            clear_catalog_values()
        record = rows[indices[0]] if len(indices) == 1 else None
        detail_caption.set(record.get("Joint No.", "") if record else "데이터 미리보기에서 편집할 검사 행 하나를 선택하세요.")
        for key, (var, entry) in detail_fields.items():
            var.set(record.get(key, "") if record else "")
            entry.configure(state="normal" if record is not None else "disabled")
        apply_detail.configure(state="normal" if record is not None else "disabled")
        update_previews()

    def apply_row_details():
        indices = selected_indices()
        if len(indices) != 1:
            return
        rows[indices[0]].update({key: var.get().strip() for key, (var, _) in detail_fields.items()})
        update_previews()
        preview.select(detail_view)

    def choose_template():
        nonlocal manual_template
        path = filedialog.askopenfilename(
            parent=parent, title="UT Excel 양식 선택", filetypes=[("Excel 양식", "*.xlsx")],
        )
        if not path:
            return
        try:
            validate_ut_template(path)
        except (OSError, ValueError, KeyError, BadZipFile) as exc:
            messagebox.showerror("UT 양식 확인", str(exc), parent=parent)
            return
        manual_template = path
        update_previews()

    def use_registered_template():
        nonlocal manual_template
        manual_template = None
        update_previews()

    def import_history(draft=False):
        nonlocal catalog
        if draft:
            from site_apps.central.src.reports.ndt_history_import import confirm_draft_rows

            work_log = getattr(getattr(app, "central_app", None), "tab_daily_work_log", None)
            incoming = work_log.checked_draft_ndt_rows("UT") if hasattr(work_log, "checked_draft_ndt_rows") else []
            if not incoming:
                messagebox.showinfo("현재 결과서 가져오기", "결과서에서 UT 행을 체크하세요.", parent=parent)
                return
            incoming = [row for row in incoming if row["_source_id"] not in seen]
            if not incoming:
                messagebox.showinfo("현재 결과서 가져오기", "선택한 행이 이미 보고서에 있습니다.", parent=parent)
                return
            if not confirm_draft_rows(parent, "UT", incoming):
                return
        elif power_mode:
            day_text = simpledialog.askstring("신인천 검사일보", "검사일자를 YYYY-MM-DD로 입력하세요.",
                                             initialvalue=date.today().isoformat(), parent=parent)
            if day_text is None:
                return
            code = simpledialog.askstring("UT 적용규격", "승인된 적용규격을 입력하세요 (KS 또는 ASME).", parent=parent)
            if code is None:
                return
            code = code.strip().upper()
            try:
                if code not in ("KS", "ASME"):
                    raise ValueError("적용규격은 KS 또는 ASME를 입력하세요.")
                incoming = power_ut_history(profile, date.fromisoformat(day_text.strip()), code)
            except (OSError, ValueError) as error:
                messagebox.showwarning("신인천 검사일보", str(error), parent=parent)
                return
            if not incoming:
                messagebox.showinfo("신인천 검사일보", "해당 날짜에 검사완료 상태의 UT 기록이 없습니다.", parent=parent)
        else:
            incoming = select_history_rows(parent, "UT")
        if not incoming:
            return
        catalog = load_report_catalog(profile)
        added = []
        for row in incoming:
            source_id = row.get("_source_id")
            if source_id and source_id in seen:
                continue
            iid = str(len(rows))
            tree.insert("", "end", iid=iid, values=tuple(smb_history_preview_row(row).values()))
            rows.append(row)
            if source_id:
                seen.add(source_id)
            added.append(iid)
        if added:
            tree.selection_set(added)
            tree.see(added[0])
            preview.select(data_view)
        refresh_selection()

    def generate_report():
        try:
            report = prepare()
            path = template_path(report)
            if not path:
                raise ValueError("선택한 UT 코드에 해당하는 양식을 확인해 주세요.")
            validate_ut_template(path, code=report["code"])
            number = report["cover"]["보고서 번호"] or f"UT-{report['code']}"
            filename = re.sub(r'[\\/:*?"<>|]+', "-", number).strip(" .-") or "UT-성적서"
            output = filedialog.asksaveasfilename(
                parent=parent, title="UT 성적서 초안 저장", initialfile=f"{filename}.xlsx",
                defaultextension=".xlsx", filetypes=[("Excel 성적서", "*.xlsx")],
            )
            if not output:
                return
            write_ut_report(path, output, report, power_mode=power_mode)
        except (OSError, ValueError, KeyError, BadZipFile) as exc:
            messagebox.showerror("UT 성적서 생성 오류", str(exc), parent=parent)
            return
        status.set(f"UT / {report['code']} 초안 저장 · 검사 행 {len(report['rows'])}개 · {output}")

    ttk.Button(files, text="...", width=3, command=choose_template).grid(row=0, column=2, padx=2, pady=2)
    ttk.Button(files, text="등록 양식 사용", command=use_registered_template).grid(row=1, column=1, sticky="w", pady=(6, 0))
    apply_detail = ttk.Button(details, text="선택 행에 적용", command=apply_row_details, state="disabled")
    apply_detail.pack(anchor="e", pady=8)
    ttk.Button(cover, text="갑지 미리보기 갱신", command=lambda: (update_previews(), preview.select(cover_view))).grid(
        row=len(cover_fields), column=1, sticky="e", pady=8,
    )
    generate = ttk.Button(tools, text="성적서 초안 생성", command=generate_report, state="disabled")
    generate.pack(side="left", padx=(0, 6))
    ttk.Button(tools, text="일보 NDT 불러오기", command=import_history).pack(side="left", padx=6)
    if profile.site_type == "smb_general":
        ttk.Button(tools, text="현재 결과서 선택 행 가져오기",
                   command=lambda: import_history(draft=True)).pack(side="left", padx=6)
    ttk.Button(tools, text="업체·품목 자동채움", command=pick_catalog_item).pack(side="left", padx=6)
    ttk.Button(tools, text="미리보기 갱신", command=update_previews).pack(side="left", padx=6)
    ttk.Button(tools, text="전체 선택", command=lambda: tree.selection_set(tree.get_children())).pack(side="left", padx=6)
    tree.bind("<<TreeviewSelect>>", refresh_selection)
    refresh_selection()
