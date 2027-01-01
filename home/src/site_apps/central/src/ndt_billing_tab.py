from copy import deepcopy
from site_apps.central.src.services.billing_storage import update_config
from site_apps.central.src.services.billing_claim_history import claim_display, claim_snapshot, split_claims
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime, timedelta
from time import perf_counter
import os
from site_apps.central.src.data_sync import get_history_path, get_process_photos_dir
from site_apps.central.src.runtime_config import replace_runtime_file, resolve_runtime_config
import json
from tkcalendar import DateEntry
from site_apps.central.src.services.ndt_calculator import calculate_billing
from site_apps.central.src.services.billing_totals import grouped_billing_totals, grouped_supply_amount
from site_apps.central.src.services.billing_summary import applied_inspection_supply, build_company_summaries
from site_apps.central.src.section_line_billing_dialog import SectionLineBillingDialog
from site_apps.central.src.services.section_line_helper import (
    extract_company_section_line_mapping,
    get_sections_for_company,
    get_lines_for_company_and_section
)

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_FILE = str(resolve_runtime_config("config.json", os.path.join(SCRIPT_DIR, "config.json")))

DEFAULT_CONFIG = {
    "MATERIAL_COST": {
        "PAUT_300A 이상": 37559,
        "PAUT_250A": 37559,
        "PAUT_200A": 37559,
        "PAUT_150A-125A": 38229,
        "PAUT_100A 이하": 38229,
        "RT_3 1/3 x 12\"": 9274,
        "RT_3 1/3 x 6\"": 8044,
        "MT_MT": 411,
        "PT_PT": 1177
    },
    "LABOR_COST": {
        "열배관": {
            "일반": {
                "PAUT_300A 이상": 65200, "PAUT_250A": 76163, "PAUT_200A": 87348, "PAUT_150A-125A": 98560, "PAUT_100A 이하": 92362,
                "RT_3 1/3 x 12\"": 51885, "RT_3 1/3 x 6\"": 51885,
                "MT_MT": 29771, "PT_PT": 30847
            },
            "야간": {
                "PAUT_300A 이상": 97800, "PAUT_250A": 114243, "PAUT_200A": 131021, "PAUT_150A-125A": 147841, "PAUT_100A 이하": 138544,
                "RT_3 1/3 x 12\"": 77833, "RT_3 1/3 x 6\"": 77833,
                "MT_MT": 44659, "PT_PT": 46272
            }
        }
    },
    "CONTRACT_QTY": {
        "열배관": {
            "일반": {
                "PAUT_300A 이상": 129,
                "PAUT_250A": 4,
                "PAUT_200A": 4,
                "PAUT_150A-125A": 1,
                "PAUT_100A 이하": 1,
                "RT_3 1/3 x 12\"": 293,
                "RT_3 1/3 x 6\"": 105,
                "MT_MT": 26,
                "PT_PT": 26
            },
            "야간": {
                "PAUT_300A 이상": 624,
                "PAUT_250A": 1,
                "PAUT_200A": 2,
                "PAUT_150A-125A": 1,
                "PAUT_100A 이하": 1,
                "RT_3 1/3 x 12\"": 43,
                "RT_3 1/3 x 6\"": 49,
                "MT_MT": 1,
                "PT_PT": 1
            }
        }
    },
}

def load_config():
    try:
        from site_apps.central.src.site_profile import get_active_profile, resolve_billing_config_path
        cfg_path = resolve_billing_config_path(get_active_profile(), CONFIG_FILE)
    except Exception:
        cfg_path = CONFIG_FILE
    if not os.path.exists(cfg_path):
        update_config(cfg_path, deepcopy(DEFAULT_CONFIG), initialize=True)
    try:
        with open(cfg_path, 'r', encoding='utf-8') as f:
            config = json.load(f)
            # Merge missing schema fields without replacing saved records or rates.
            def merge_missing(target, defaults):
                for key, value in defaults.items():
                    if key not in target:
                        target[key] = deepcopy(value)
                    elif isinstance(target[key], dict) and isinstance(value, dict):
                        merge_missing(target[key], value)
            merge_missing(config, DEFAULT_CONFIG)
            # Migrate old config to district heating schema
            if "열배관" in config.get("LABOR_COST", {}):
                config["LABOR_COST"]["열배관"] = config["LABOR_COST"].pop("열배관")
                config["LABOR_COST"].pop("플랜트(관리소)", None)
                # Persist migrated settings on the next successful atomic save.
                    
            return config
    except (OSError, ValueError) as error:
        raise RuntimeError(f'기성 설정을 읽지 못했습니다. 원본 파일을 확인해주세요: {error}') from error

def save_config(config, *, expected=None):
    try:
        from site_apps.central.src.site_profile import get_active_profile, resolve_billing_config_path
        cfg_path = resolve_billing_config_path(get_active_profile(), CONFIG_FILE)
    except Exception:
        cfg_path = CONFIG_FILE
    return update_config(cfg_path, config, expected=expected)

# 글로벌 변수
CONFIG = load_config()
MATERIAL_COST = CONFIG["MATERIAL_COST"]
LABOR_COST = CONFIG["LABOR_COST"]
CONTRACT_QTY = CONFIG.get("CONTRACT_QTY", DEFAULT_CONFIG["CONTRACT_QTY"])

def matches_previous_claim(records, contracts):
    """Flag identical cumulative quantities and amounts for review, never discard by amount alone."""
    if not records or not contracts:
        return False
    grouped = grouped_billing_totals(records, contracts)
    if not grouped or not grouped.keys() <= contracts.keys():
        return False
    for key, fields in contracts.items():
        row = grouped.get(key, {})
        previous_qty = float(str(fields["p_qty"].get()).replace(",", "") or 0)
        previous_amount = int(str(fields["prev"].get()).replace(",", "") or 0)
        if (round(row.get("qty", 0), 4) != round(previous_qty, 4)
                or row.get("amount", 0) != previous_amount):
            return False
    return any(row["qty"] > 0 for row in grouped.values())


class NDTCalculatorTab(ttk.Frame):
    def __init__(self, parent, main_app=None):
        super().__init__(parent)
        self.main_app = main_app
        # self.title("비파괴검사 기성 산출 계산기 (가산~가평)")
        # self.geometry("1150x800")  
        self.configure(padding=10)
        self.style = ttk.Style()
        if self.style.theme_use() != "clam":
            self.style.theme_use("clam")
        
        self.records = [] # 저장된 기록 목록
        
        # self.create_menu()
        self.create_widgets()
        # self.protocol("WM_DELETE_WINDOW", self.on_closing)
        self._restore_billing_state(CONFIG.get('BILLING_STATE', {}))
        self._billing_base = deepcopy(CONFIG)
        self.load_billing_records()
        
    def load_billing_records(self):
        global CONFIG
        self.records = deepcopy(CONFIG.get("BILLING_RECORDS", []))
        if hasattr(self, '_refresh_billing_filter_combos'):
            self._refresh_billing_filter_combos()
        else:
            self.filter_billing_tree()

    def filter_billing_tree(self, event=None):
        if not hasattr(self, 'tree'):
            return
        for item in self.tree.get_children():
            self.tree.delete(item)

        sel_site = getattr(self, 'cb_billing_site', None)
        sel_site_val = sel_site.get().strip() if sel_site else '전체'
        sel_sec = getattr(self, 'cb_billing_section', None)
        sel_sec_val = sel_sec.get().strip() if sel_sec else '전체'
        sel_line = getattr(self, 'cb_billing_line', None)
        sel_line_val = sel_line.get().strip() if sel_line else '전체'
        sel_type = getattr(self, 'cb_billing_type', None)
        sel_type_val = sel_type.get().strip().upper() if sel_type else '전체'

        total_paut = 0.0
        total_rt = 0.0
        total_mt = 0.0
        total_pt = 0.0
        filtered_records = []

        for idx, res in enumerate(self.records):
            comp = str(res.get("company", "") or res.get("actual_company", "")).strip()
            sec = str(res.get("section", "")).strip()
            line = str(res.get("line", "")).strip()
            loc = str(res.get("loc", "")).strip()
            ndt_type = str(res.get("ndt_type", "")).upper()

            if sel_site_val and sel_site_val not in ('전체', '(전체)', '전체 업체'):
                if comp != sel_site_val and sel_site_val not in loc:
                    continue

            if sel_sec_val and sel_sec_val not in ('전체', '(전체)', '전체 구간'):
                if sec:
                    if sec != sel_sec_val:
                        continue
                else:
                    if f"/ {sel_sec_val} /" not in loc and sel_sec_val not in loc:
                        continue

            if sel_line_val and sel_line_val not in ('전체', '(전체)', '전체 라인'):
                if line:
                    if sel_line_val.lower() not in line.lower():
                        continue
                else:
                    if sel_line_val.lower() not in loc.lower():
                        continue

            if sel_type_val and sel_type_val not in ('전체', '(전체)', '전체 종류'):
                if sel_type_val not in ndt_type:
                    continue

            filtered_records.append(res)
            unit_price = res.get("unit_price", 0)
            if unit_price == 0 and res.get("qty", 0) > 0:
                unit_price = int(res.get("subtotal", 0) / res.get("qty"))

            qty = float(res.get("qty", 0.0))
            tag_name = "tag_other"
            if "PAUT" in ndt_type or "UT" in ndt_type:
                tag_name = "tag_paut"
                total_paut += qty
            elif "RT" in ndt_type:
                tag_name = "tag_rt"
                total_rt += qty
            elif "MT" in ndt_type:
                tag_name = "tag_mt"
                total_mt += qty
            elif "PT" in ndt_type:
                tag_name = "tag_pt"
                total_pt += qty

            self.tree.insert("", tk.END, values=(
                res.get("date", ""), comp or res.get("company", ""), loc, res.get("ndt_type", ""), res.get("work_time", ""), 
                res.get("material_type", ""), f"{qty:.4f}", res.get("unit", ""),
                f"{unit_price:,}", f"{res.get('subtotal', 0):,}"
            ), tags=(str(idx), tag_name))

        if hasattr(self, 'subtotal_var'):
            total_amt = grouped_supply_amount(filtered_records, self.contract_vars) if hasattr(self, 'contract_vars') else sum(r.get('subtotal', 0) for r in filtered_records)
            summary_parts = []
            if total_paut > 0:
                summary_parts.append(f"PAUT: {total_paut:,.4f} M")
            if total_rt > 0:
                summary_parts.append(f"RT: {int(total_rt):,} 매")
            if total_mt > 0:
                summary_parts.append(f"MT: {total_mt:,.4f} M")
            if total_pt > 0:
                summary_parts.append(f"PT: {total_pt:,.4f} M")
            summary_text = "  |  ".join(summary_parts) if summary_parts else "물량 없음"
            filter_badge = f" [필터: {len(filtered_records)}/{len(self.records)}건]" if len(filtered_records) != len(self.records) else ""
            self.subtotal_var.set(f"[소계] {summary_text}  |  총 공급가액: {total_amt:,} 원{filter_badge}")

        if hasattr(self, 'update_qty_summary') and (not sel_site_val or sel_site_val == '전체') and (not sel_sec_val or sel_sec_val == '전체') and (not sel_line_val or sel_line_val == '전체') and (not sel_type_val or sel_type_val == '전체'):
            self.update_qty_summary()

    def _capture_billing_state(self):
        return {
            'forecast_start': self.forecast_start.get(),
            'claims': deepcopy(self.claims),
            'round': self.round_var.get(),
            'contract': {key: {field: values[field].get() for field in ('c_qty', 'contract', 'p_qty', 'prev')}
                         for key, values in self.contract_vars.items()},
            'expenses': {key: {field: values[field].get() for field in ('budget', 'prev', 'curr')}
                         for key, values in self.exp_vars.items()},
            'total': {'contract': self.total_contract_var.get(), 'prev': self.total_prev_var.get()},
        }

    def _restore_billing_state(self, state):
        if not state:
            return
        self.round_var.set(state.get('round', 1))
        self.claims = deepcopy(state.get('claims', {}))
        self.forecast_start.set(state.get('forecast_start', ''))
        for section, variables in (('contract', self.contract_vars), ('expenses', self.exp_vars)):
            for key, fields in state.get(section, {}).items():
                if key in variables:
                    for field, value in fields.items():
                        if field in variables[key]:
                            variables[key][field].set(value)
        for field, variable in (('contract', self.total_contract_var), ('prev', self.total_prev_var)):
            if field in state.get('total', {}):
                variable.set(state['total'][field])
        # 기존 중앙지사 제1회 제출분은 2026-11-25까지 마감됐다.
        if ('forecast_start' not in state and self.round_var.get() == 2
                and self.get_int(self.total_contract_var) == 288268000
                and self.get_int(self.total_prev_var) == 94013000):
            self.forecast_start.set('2026-11-26')

    def save_billing_records(self):
        global CONFIG
        candidate = deepcopy(CONFIG)
        candidate['BILLING_RECORDS'] = deepcopy(self.records)
        candidate['BILLING_STATE'] = self._capture_billing_state()
        try:
            changes = {key: candidate[key] for key in ('BILLING_RECORDS', 'BILLING_STATE')}
            saved = save_config(changes, expected=self._billing_base)
            candidate['BILLING_REVISION'] = saved['BILLING_REVISION']
            self._billing_base = deepcopy(candidate)
        except (OSError, RuntimeError, ValueError) as error:
            self._preserve_unsaved_billing(error)
            return False
        except Exception as error:
            self._preserve_unsaved_billing(error)
            return False
        CONFIG.clear()
        CONFIG.update(candidate)
        return True

    def _preserve_unsaved_billing(self, error):
        import tempfile
        from pathlib import Path
        self._pending_billing = (deepcopy(self.records), self._capture_billing_state(), self._billing_base)
        try:
            root = Path(os.environ.get("LOCALAPPDATA") or tempfile.gettempdir()) / "PMI" / "central" / "기성복구"
            root.mkdir(parents=True, exist_ok=True)
            with tempfile.NamedTemporaryFile(dir=root, prefix=f"제{self.round_var.get()}회_미저장_{datetime.now():%Y%m%d_%H%M%S}_",
                                             suffix=".ndt", delete=False, mode="w", encoding="utf-8") as file:
                json.dump(self._project_snapshot(), file, ensure_ascii=False, indent=2)
                file.flush()
                os.fsync(file.fileno())
            notice = f"이 PC에 미저장본을 보관했습니다.\n{file.name}"
        except Exception as exc:
            notice = f"복구 파일 저장 실패: {exc}\n창을 닫지 말고 '미저장본 복원'을 사용하세요."
        self.load_billing_records()
        messagebox.showwarning("기성 저장 보류", f"{error}\n\n{notice}\n"
                               "동기화 후 '최신 이력 읽기'로 확인하고 필요한 작업만 다시 반영하세요.", parent=self)

    def _reload_shared_billing(self):
        if not messagebox.askyesno("최신 이력 읽기", "화면의 입력을 공유 자료로 교체할까요? 작성 중인 내용은 먼저 작업 저장하세요.",
                                   default=messagebox.NO, parent=self):
            return
        try:
            try:
                from site_apps.central.src.site_profile import get_active_profile, resolve_billing_config_path
                cfg_path = resolve_billing_config_path(get_active_profile(), CONFIG_FILE)
            except Exception:
                cfg_path = CONFIG_FILE
            if not os.path.isfile(cfg_path):
                raise OSError("기성 공유 설정을 찾을 수 없습니다. 동기화 후 다시 확인하세요.")
            latest = load_config()
            self._restore_billing_state(latest.get('BILLING_STATE', {'round': 1}))
            CONFIG.clear()
            CONFIG.update(latest)
            self._billing_base = deepcopy(latest)
            self.load_billing_records()
            self.update_qty_summary()
        except Exception as exc:
            messagebox.showerror("최신 이력 읽기 실패", str(exc), parent=self)

    def _recover_pending(self):
        if not hasattr(self, '_pending_billing'):
            messagebox.showinfo("미저장본", "현재 창에 보류된 작업이 없습니다.", parent=self)
            return
        if messagebox.askyesno("미저장본 복원", "저장 보류 당시 내용을 화면에만 복원할까요?\n최신 이력을 확인한 뒤 필요한 작업만 반영하세요.",
                               parent=self, default=messagebox.NO):
            self.records, state, self._billing_base = deepcopy(self._pending_billing)
            self._restore_billing_state(state)
            self.filter_billing_tree()
            self.update_qty_summary()

    def save_ui_state(self):
        try:
            widths = {}
            for col in self.tree["columns"]:
                widths[col] = self.tree.column(col, "width")
            global CONFIG
            CONFIG["TREE_WIDTHS"] = widths
            
            if hasattr(self, 'work_pane'):
                try:
                    # tk.PanedWindow는 sash_coord(n)로 sash 위치를 반환
                    sash_x, sash_y = self.work_pane.sash_coord(0)
                    CONFIG["SASH_POS"] = int(sash_x)
                except:
                    pass
                
            save_config({k: CONFIG[k] for k in ("TREE_WIDTHS", "SASH_POS") if k in CONFIG})
        except:
            pass
        
    def create_menu(self):
        menubar = tk.Menu(self)
        
        file_menu = tk.Menu(menubar, tearoff=0)
        file_menu.add_command(label="작업 불러오기 (Load)", command=self.load_project)
        file_menu.add_command(label="작업 저장하기 (Save)", command=self.save_project)
        file_menu.add_separator()
        file_menu.add_command(label="계약 현황 확인 (Contract Status)", command=self.show_contract_status)
        file_menu.add_command(label="단가 설정 (Settings)", command=self.open_settings)
        file_menu.add_separator()
        file_menu.add_command(label="종료", command=self.quit)
        
        menubar.add_cascade(label="파일 (File)", menu=file_menu)
        # self.config(menu=menubar)

    def _init_billing_contract_state(self):
        """기성 계약관리(서브탭 2)의 데이터 변수와 계산 콜백만 즉시 초기화한다."""
        self.round_var = tk.IntVar(value=1)
        self.claims = {}
        self.forecast_start = tk.StringVar(value="")

        def format_currency(*args, var=None):
            try:
                val = var.get().replace(',', '')
                if val:
                    formatted = f"{int(val):,}"
                    if var.get() != formatted:
                        var.set(formatted)
            except ValueError:
                pass

        def get_int(var):
            try:
                return int(str(var.get()).replace(',', ''))
            except Exception:
                return 0

        def get_float(var):
            try:
                return float(str(var.get()).replace(',', ''))
            except Exception:
                return 0.0

        def format_qty(*args, var=None):
            try:
                val = var.get().replace(',', '')
                if not val or val == '.' or val.endswith('.'):
                    return
                if '.' not in val:
                    formatted = f"{int(val):,}"
                    if var.get() != formatted:
                        var.set(formatted)
            except ValueError:
                pass

        self._format_currency = format_currency
        self._format_qty = format_qty
        self.get_int = get_int
        self.get_float = get_float

        self.contract_vars = {}
        self._billing_contract_rows_meta = []

        locations = ["열배관"]
        times = ["일반", "야간"]
        materials = [
            ("PAUT_300A 이상", "PAUT 300A 이상"),
            ("PAUT_250A", "PAUT 250A"),
            ("PAUT_200A", "PAUT 200A"),
            ("PAUT_150A-125A", "PAUT 150A-125A"),
            ("PAUT_100A 이하", "PAUT 100A 이하"),
            ("RT_3 1/3 x 12\"", 'RT 3 1/3 x 12"'),
            ("RT_3 1/3 x 6\"", 'RT 3 1/3 x 6"'),
            ("MT_MT", "MT"),
            ("PT_PT", "PT")
        ]

        for loc in locations:
            for t_time in times:
                for m_key, m_name in materials:
                    unit = "매" if m_key.startswith("RT") else "M"
                    full_key = f"{loc}_{t_time}_{m_key}"
                    self._billing_contract_rows_meta.append((loc, t_time, m_key, m_name, unit, full_key))

                    val = 0
                    if isinstance(CONTRACT_QTY.get(loc), dict) and isinstance(CONTRACT_QTY[loc].get(t_time), dict):
                        val = CONTRACT_QTY[loc][t_time].get(m_key, 0)
                    else:
                        flat_key = f"{m_key}_야간" if t_time == "야간" else m_key
                        val = CONTRACT_QTY.get(flat_key, 0)

                    formatted_val = f"{int(val):,}" if float(val).is_integer() else f"{float(val):,.2f}"
                    c_qty = tk.StringVar(value=formatted_val)
                    p_qty = tk.StringVar(value="0")
                    curr_qty = tk.StringVar(value="0")

                    unit_cost = 0
                    try:
                        lab_unit = LABOR_COST[loc][t_time].get(m_key, 0)
                        mat_unit = MATERIAL_COST.get(m_key, 0)
                        oh = int(lab_unit * float(self.overhead_rate_var.get()) / 100.0)
                        tech = int((lab_unit + oh) * float(self.tech_fee_rate_var.get()) / 100.0)
                        unit_cost = mat_unit + lab_unit + oh + tech
                    except Exception as e:
                        print(e)

                    amt = float(val) * unit_cost
                    c_var = tk.StringVar(value=f"{int(amt):,}")
                    p_var = tk.StringVar(value="0")
                    c_price_var = tk.StringVar(value=f"{int(unit_cost):,}")
                    rem_qty = tk.StringVar(value=formatted_val)
                    c_qty.trace_add("write", lambda *a, v=c_qty: format_qty(var=v))
                    p_qty.trace_add("write", lambda *a, v=p_qty: format_qty(var=v))

                    def update_rem_qty(*args, k=full_key):
                        try:
                            c = self.get_float(self.contract_vars[k]["c_qty"])
                            p = self.get_float(self.contract_vars[k]["p_qty"])
                            cur = self.get_float(self.contract_vars[k]["curr_qty"])
                            rem = c - p - cur
                            formatted_rem = f"{int(rem):,}" if rem.is_integer() else f"{rem:,.2f}"
                            self.contract_vars[k]["rem_qty"].set(formatted_rem)
                            lbl_rem = self.contract_vars[k].get("lbl_rem")
                            if lbl_rem is not None:
                                lbl_rem.config(foreground="red" if rem < 0 else "blue")
                        except Exception:
                            pass

                    c_qty.trace_add("write", update_rem_qty)
                    p_qty.trace_add("write", update_rem_qty)
                    curr_qty.trace_add("write", update_rem_qty)

                    c_var.trace_add("write", lambda *a, v=c_var: format_currency(var=v))
                    p_var.trace_add("write", lambda *a, v=p_var: format_currency(var=v))

                    self.contract_vars[full_key] = {
                        "c_qty": c_qty, "p_qty": p_qty, "curr_qty": curr_qty, "rem_qty": rem_qty, "lbl_rem": None,
                        "c_price": unit_cost, "c_price_var": c_price_var, "contract": c_var, "prev": p_var
                    }

        self.total_contract_amt_var = tk.StringVar(value="총 계약금액: 0 원")

        def update_total_contract_amt(*args):
            total = 0
            for k, v in self.contract_vars.items():
                total += self.get_int(v["contract"])
            if hasattr(self, 'exp_vars'):
                for k, v in self.exp_vars.items():
                    total += self.get_int(v["budget"])
            else:
                total += 86944000
            self.total_contract_amt_var.set(f"총 계약금액 (부가세 별도): {total:,} 원")

        self._update_total_contract_amt = update_total_contract_amt
        for k, v in self.contract_vars.items():
            v["contract"].trace_add("write", update_total_contract_amt)
        update_total_contract_amt()

        self.total_contract_var = tk.StringVar(value="288,268,000")
        self.total_contract_var.trace_add("write", lambda *a, v=self.total_contract_var: format_currency(var=v))
        self.total_prev_var = tk.StringVar(value="0")
        self.total_prev_var.trace_add("write", lambda *a, v=self.total_prev_var: format_currency(var=v))

        self.exp_vars = {}
        self._billing_exp_items_meta = [
            ("equip", "원자력 안전부담금", 343000),
            ("safety", "안전관리비 (미사용)", 0),
            ("travel", "주재비 (미사용)", 0),
            ("print", "도서인쇄비 (미사용)", 0),
            ("liability", "손해배상공제 수수료", 1613000)
        ]

        for k, name, budget in self._billing_exp_items_meta:
            b_var = tk.StringVar(value=f"{budget:,}")
            p_var = tk.StringVar(value="0")
            c_var = tk.IntVar(value=0)
            r_var = tk.StringVar(value=f"{budget:,}")

            def update_rem(*args, kv=k):
                try:
                    b = self.get_float(self.exp_vars[kv]["budget"])
                    p = self.get_float(self.exp_vars[kv]["prev"])
                    c = float(self.exp_vars[kv]["curr"].get())
                    rem = b - p - c
                    self.exp_vars[kv]["rem"].set(f"{int(rem):,}" if rem.is_integer() else f"{rem:,.2f}")
                    lbl_w = self.exp_vars[kv].get("lbl")
                    if lbl_w is not None:
                        lbl_w.config(foreground="red" if rem < 0 else "blue")
                except Exception:
                    pass

            b_var.trace_add("write", lambda *a, v=b_var: format_currency(var=v))
            p_var.trace_add("write", lambda *a, v=p_var: format_currency(var=v))
            b_var.trace_add("write", update_rem)
            p_var.trace_add("write", update_rem)
            c_var.trace_add("write", update_rem)

            self.exp_vars[k] = {"budget": b_var, "prev": p_var, "curr": c_var, "rem": r_var, "lbl": None}

        self.equip_cost_var = self.exp_vars["equip"]["curr"]
        self.safety_cost_var = self.exp_vars["safety"]["curr"]
        self.travel_cost_var = self.exp_vars["travel"]["curr"]
        self.print_cost_var = self.exp_vars["print"]["curr"]
        self.liability_cost_var = self.exp_vars["liability"]["curr"]

    def _ensure_billing_tab_ui(self):
        """'📑 2. 기성 계약관리' 서브탭이 처음 화면에 표시될 때 위젯을 생성한다."""
        if getattr(self, '_billing_tab_ui_built', False):
            return
        self._billing_tab_ui_built = True
        tab_billing = self.tab_billing

        billing_container = ttk.Frame(tab_billing)
        billing_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        round_frame = ttk.Frame(billing_container)
        round_frame.pack(fill=tk.X, pady=(0, 10))

        ttk.Label(round_frame, text="기성 청구 회차: 제", font=("Arial", 11, "bold")).pack(side=tk.LEFT)
        ttk.Entry(round_frame, textvariable=self.round_var, width=5, justify="center", font=("Arial", 11, "bold")).pack(side=tk.LEFT, padx=5)
        ttk.Label(round_frame, text="회", font=("Arial", 11, "bold")).pack(side=tk.LEFT)

        ttk.Button(round_frame, text="📦 다음 회차로 이월 (전회 누적 & 금회 초기화)", command=self.carry_over_round, style="Warning.TButton").pack(side=tk.RIGHT)
        self.duplicate_button = ttk.Button(round_frame, text="전회 중복 확인", command=self.review_previous_claim)
        ttk.Button(round_frame, text="최신 이력 읽기", command=self._reload_shared_billing).pack(side=tk.RIGHT)
        ttk.Button(round_frame, text="미저장본 복원", command=self._recover_pending).pack(side=tk.RIGHT, padx=4)
        ttk.Button(round_frame, text="청구 이력", command=self.show_claims).pack(side=tk.RIGHT, padx=4)
        ttk.Button(round_frame, text="📂 이전 백업 불러오기 (.ndt)", command=self.load_project, style="Info.TButton").pack(side=tk.RIGHT, padx=10)

        content_frame = ttk.Frame(billing_container)
        content_frame.pack(fill=tk.BOTH, expand=True)
        content_frame.columnconfigure(0, weight=2)
        content_frame.columnconfigure(1, weight=1)
        content_frame.rowconfigure(0, weight=1)

        contract_frame = ttk.LabelFrame(content_frame, text="항목별 계약 및 전회 기성 (세액 미포함)", padding=10)
        contract_frame.grid(row=0, column=0, sticky='nsew', padx=(0, 10))

        ttk.Button(contract_frame, text="⚡ 프로젝트 총 계약수량 자동입력", command=self.auto_load_contract_qty, style="Primary.TButton").pack(fill=tk.X, pady=(0, 10))

        contract_canvas = tk.Canvas(contract_frame, highlightthickness=0, height=200)
        contract_scrollbar = ttk.Scrollbar(contract_frame, orient="vertical", command=contract_canvas.yview)
        contract_canvas.configure(yscrollcommand=contract_scrollbar.set)

        contract_canvas.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
        contract_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        contract_inner_frame = ttk.Frame(contract_canvas)
        contract_window = contract_canvas.create_window((0, 0), window=contract_inner_frame, anchor="nw")

        contract_inner_frame.bind("<Configure>", lambda e: contract_canvas.configure(scrollregion=contract_canvas.bbox("all")))
        contract_canvas.bind("<Configure>", lambda e: contract_canvas.itemconfig(contract_window, width=e.width))

        headers = ["구간", "시간", "항목", "단위", "계약수량", "전회수량", "금회수량", "잔여수량", "계약단가", "계약금액", "전회금액"]
        for i, h in enumerate(headers):
            ttk.Label(contract_inner_frame, text=h, font=("Arial", 9, "bold"), anchor="center").grid(row=0, column=i, padx=5, pady=2, sticky="ew")

        for row_idx, (loc, t_time, m_key, m_name, unit, full_key) in enumerate(self._billing_contract_rows_meta, start=1):
            v = self.contract_vars[full_key]
            ttk.Label(contract_inner_frame, text=loc).grid(row=row_idx, column=0, sticky="w", padx=2)
            ttk.Label(contract_inner_frame, text=t_time).grid(row=row_idx, column=1, sticky="w", padx=2)
            ttk.Label(contract_inner_frame, text=m_name).grid(row=row_idx, column=2, sticky="w", padx=2)
            ttk.Label(contract_inner_frame, text=unit).grid(row=row_idx, column=3, padx=2)

            ttk.Entry(contract_inner_frame, textvariable=v["c_qty"], width=8).grid(row=row_idx, column=4, padx=1, pady=1)
            ttk.Entry(contract_inner_frame, textvariable=v["p_qty"], width=8).grid(row=row_idx, column=5, padx=1, pady=1)
            ttk.Label(contract_inner_frame, textvariable=v["curr_qty"], width=6, anchor="e", foreground="green").grid(row=row_idx, column=6, padx=1, pady=1)
            rem_fg = "red" if self.get_float(v["rem_qty"]) < 0 else "blue"
            lbl_rem = ttk.Label(contract_inner_frame, textvariable=v["rem_qty"], width=8, anchor="e", font=("Arial", 9, "bold"), foreground=rem_fg)
            lbl_rem.grid(row=row_idx, column=7, padx=1, pady=1)
            v["lbl_rem"] = lbl_rem

            ttk.Label(contract_inner_frame, textvariable=v["c_price_var"], anchor="e", width=12).grid(row=row_idx, column=8, padx=2, pady=1)
            ttk.Entry(contract_inner_frame, textvariable=v["contract"], width=12).grid(row=row_idx, column=9, padx=1, pady=1)
            ttk.Entry(contract_inner_frame, textvariable=v["prev"], width=12).grid(row=row_idx, column=10, padx=1, pady=1)

        ttk.Label(contract_frame, textvariable=self.total_contract_amt_var, font=("Arial", 11, "bold"), foreground="blue").pack(side=tk.BOTTOM, pady=10, anchor="e")

        def _on_contract_mousewheel(event):
            try:
                if str(event.widget).startswith(str(contract_frame)):
                    delta = event.delta
                    if event.num == 4:
                        delta = 120
                    if event.num == 5:
                        delta = -120
                    contract_canvas.yview_scroll(int(-1 * (delta / 120)), "units")
            except Exception:
                pass

        contract_frame.bind_all("<MouseWheel>", _on_contract_mousewheel, add='+')
        contract_frame.bind_all("<Button-4>", _on_contract_mousewheel, add='+')
        contract_frame.bind_all("<Button-5>", _on_contract_mousewheel, add='+')

        f = ttk.Frame(contract_frame)
        f.pack(side=tk.BOTTOM, fill=tk.X, pady=2, before=contract_canvas)
        ttk.Label(f, text="[프로젝트 총액]", width=12, font=("Arial", 9, "bold")).grid(row=0, column=0, rowspan=2, sticky=tk.W)
        ttk.Label(f, text="계약 총액:").grid(row=0, column=1, sticky=tk.W)
        ttk.Entry(f, textvariable=self.total_contract_var, width=15).grid(row=0, column=2, padx=2)
        ttk.Label(f, text="원").grid(row=0, column=3)

        ttk.Label(f, text="전회 총액:").grid(row=1, column=1, sticky=tk.W, pady=2)
        ttk.Entry(f, textvariable=self.total_prev_var, width=15).grid(row=1, column=2, padx=2)
        ttk.Label(f, text="원").grid(row=1, column=3)
        f.columnconfigure(4, weight=1)
        self.progress_rates = ttk.Label(f, font=("맑은 고딕", 9, "bold"))
        self.progress_rates.grid(row=0, column=4, sticky="w", padx=12)
        self.progress_bar = ttk.Progressbar(f, maximum=100, length=120)
        self.progress_bar.grid(row=1, column=4, sticky="ew", padx=12)
        self.progress_balance = ttk.Label(f, anchor="e")
        self.progress_balance.grid(row=0, column=5, rowspan=2, sticky="e")
        for var in (self.total_contract_var, self.total_prev_var,
                    *(item["curr"] for item in self.exp_vars.values())):
            var.trace_add("write", self._display_progress)
        tab_billing.bind("<Map>", self._refresh_progress, add="+")
        for values in self.contract_vars.values():
            for field in ("p_qty", "prev"):
                values[field].trace_add("write", self._schedule_progress_review)
        self.round_var.trace_add("write", self._schedule_progress_review)
        self._refresh_progress()

        exp_frame = ttk.LabelFrame(content_frame, text="기타 경비 및 실비 정산 (월간)", padding=10)
        exp_frame.grid(row=0, column=1, sticky='nsew')

        hf = ttk.Frame(exp_frame)
        hf.pack(fill=tk.X, pady=2)
        ttk.Label(hf, text="항목", width=18, font=("Arial", 9, "bold")).grid(row=0, column=0, padx=2)
        ttk.Label(hf, text="책정예산", width=12, font=("Arial", 9, "bold")).grid(row=0, column=1, padx=2)
        ttk.Label(hf, text="전회청구액", width=12, font=("Arial", 9, "bold")).grid(row=0, column=2, padx=2)
        ttk.Label(hf, text="금회청구액", width=12, font=("Arial", 9, "bold")).grid(row=0, column=3, padx=2)
        ttk.Label(hf, text="잔여예산", width=12, font=("Arial", 9, "bold")).grid(row=0, column=4, padx=2)

        for k, name, _budget in self._billing_exp_items_meta:
            ev = self.exp_vars[k]
            ef = ttk.Frame(exp_frame)
            ef.pack(fill=tk.X, pady=2)

            ttk.Label(ef, text=name, width=18).grid(row=0, column=0, padx=2)
            ttk.Entry(ef, textvariable=ev["budget"], width=12).grid(row=0, column=1, padx=2)
            ttk.Entry(ef, textvariable=ev["prev"], width=12).grid(row=0, column=2, padx=2)
            ttk.Entry(ef, textvariable=ev["curr"], width=12).grid(row=0, column=3, padx=2)
            exp_fg = "red" if self.get_float(ev["rem"]) < 0 else "blue"
            lbl = ttk.Label(ef, textvariable=ev["rem"], width=12, anchor="e", font=("Arial", 9, "bold"), foreground=exp_fg)
            lbl.grid(row=0, column=4, padx=2)
            ev["lbl"] = lbl

            if k == "equip":
                btn = ttk.Button(ef, text="계산기", width=6, command=lambda v=ev["curr"]: self.open_equip_calculator(v))
                btn.grid(row=0, column=5, padx=2)

        panel = ttk.LabelFrame(exp_frame, text="감독일보 기준 예상 기성 (부가세 별도)", padding=8)
        panel.pack(fill=tk.X, pady=12)
        controls = ttk.Frame(panel)
        controls.pack(fill=tk.X)
        ttk.Label(controls, text="금회 시작일").pack(side=tk.LEFT)
        from site_apps.central.src.views.date_controls import OptionalDate
        OptionalDate(controls, '금회 시작일 선택', self.forecast_start).pack(side=tk.LEFT, padx=5)
        ttk.Button(controls, text="새로고침", width=8, command=self._refresh_progress).pack(side=tk.LEFT)
        ttk.Button(controls, text="시작일 저장", width=10, command=self._save_log_start).pack(side=tk.LEFT, padx=4)
        self.log_period = ttk.Label(panel, wraplength=425)
        self.log_period.pack(anchor="w", pady=4)
        self.log_amount = ttk.Label(panel, font=("맑은 고딕", 11, "bold"), foreground="#1458a0")
        self.log_amount.pack(anchor="w")
        self.log_details = ttk.Label(panel, wraplength=430)
        self.log_details.pack(anchor="w", pady=4)
        for var in (self.forecast_start, self.loc_type_var, self.overhead_rate_var, self.tech_fee_rate_var):
            var.trace_add("write", self._schedule_progress_review)
        self._refresh_progress()

    def create_widgets(self):
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill=tk.BOTH, expand=True, pady=(0, 10))
        
        tab_work = ttk.Frame(self.notebook)
        self.notebook.add(tab_work, text="📋 1. 일일 작업 기록 및 목록")
        
        tab_billing = ttk.Frame(self.notebook)
        self.tab_billing = tab_billing
        self._billing_tab_ui_built = False
        self.notebook.add(tab_billing, text="📑 2. 기성 계약관리")
        tab_billing.bind("<Map>", lambda _e: self._ensure_billing_tab_ui(), add="+")
        # --- TAB 1: WORK (입력 폼 및 목록 사이드바이사이드) ---
        self.work_pane = tk.PanedWindow(tab_work, orient=tk.HORIZONTAL, sashrelief=tk.RAISED, sashwidth=5, bg="#b0b0b0")
        self.work_pane.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        left_outer_frame = ttk.Frame(self.work_pane)
        # self.work_pane.add(left_outer_frame, stretch="always")
        
        left_canvas = tk.Canvas(left_outer_frame, highlightthickness=0)
        left_scroll = ttk.Scrollbar(left_outer_frame, orient="vertical", command=left_canvas.yview)
        left_canvas.configure(yscrollcommand=left_scroll.set)
        
        left_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        left_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        left_frame = ttk.Frame(left_canvas)
        left_window = left_canvas.create_window((0, 0), window=left_frame, anchor="nw")
        
        left_frame.bind("<Configure>", lambda e: left_canvas.configure(scrollregion=left_canvas.bbox("all")))
        left_canvas.bind("<Configure>", lambda e: left_canvas.itemconfig(left_window, width=e.width))
        
        def _on_mousewheel(event):
            try:
                # Scroll only when mouse is within the outer frame
                if str(event.widget).startswith(str(left_outer_frame)):
                    delta = event.delta
                    if event.num == 4: delta = 120
                    if event.num == 5: delta = -120
                    left_canvas.yview_scroll(int(-1*(delta/120)), "units")
            except:
                pass
                
        # Safe binding for mouse wheel
        left_outer_frame.bind_all("<MouseWheel>", _on_mousewheel, add='+')
        left_outer_frame.bind_all("<Button-4>", _on_mousewheel, add='+')
        left_outer_frame.bind_all("<Button-5>", _on_mousewheel, add='+')
        
        info_frame1 = ttk.Frame(left_frame)
        info_frame1.pack(fill=tk.X, pady=(0, 5))
        ttk.Label(info_frame1, text="• 검사일자:", font=("Arial", 10, "bold")).pack(side=tk.LEFT)
        self.date_var = tk.StringVar(value=datetime.now().strftime('%Y-%m-%d'))
        self.date_entry = DateEntry(info_frame1, textvariable=self.date_var, width=13, date_pattern='yyyy-mm-dd', locale='ko_KR', state='readonly', background='darkblue', foreground='white', borderwidth=2)
        self.date_entry.pack(side=tk.LEFT, padx=5)
        
        ttk.Label(info_frame1, text="• 업체명:", font=("Arial", 10, "bold")).pack(side=tk.LEFT, padx=(10, 0))
        self.company_var = tk.StringVar(value="")
        ttk.Entry(info_frame1, textvariable=self.company_var, width=15).pack(side=tk.LEFT, padx=5)
        
        info_frame2 = ttk.Frame(left_frame)
        info_frame2.pack(fill=tk.X, pady=(0, 10))
        ttk.Label(info_frame2, text="• 작업구간 (Joint No 등):", font=("Arial", 10, "bold")).pack(side=tk.LEFT)
        self.loc_var = tk.StringVar(value="")
        ttk.Entry(info_frame2, textvariable=self.loc_var).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)

        ttk.Label(left_frame, text="1. 검사 종류", font=("Arial", 11, "bold")).pack(anchor=tk.W, pady=(10, 5))
        self.ndt_type_var = tk.StringVar(value="PAUT")
        type_frame = ttk.Frame(left_frame)
        type_frame.pack(fill=tk.X, pady=5)
        for t in ["PAUT", "RT", "MT", "PT"]:
            ttk.Radiobutton(type_frame, text=t, value=t, variable=self.ndt_type_var, command=self.update_dynamic_ui).pack(side=tk.LEFT, padx=10)
            
        ttk.Label(left_frame, text="2. 작업 구분 (시간대)", font=("Arial", 11, "bold")).pack(anchor=tk.W, pady=(10, 5))
        
        self.loc_type_var = tk.StringVar(value="열배관")
        self.work_time_var = tk.StringVar(value="일반")
        
        type_time_frame2 = ttk.Frame(left_frame)
        type_time_frame2.pack(fill=tk.X, pady=2)
        ttk.Label(type_time_frame2, text="시간:").pack(side=tk.LEFT)
        for t in ["일반", "야간"]:
            ttk.Radiobutton(type_time_frame2, text=t, value=t, variable=self.work_time_var).pack(side=tk.LEFT, padx=5)

        self.material_lbl = ttk.Label(left_frame, text="3. 세부 규격 및 조건", font=("Arial", 11, "bold"))
        self.material_lbl.pack(anchor=tk.W, pady=(10, 5))
        self.material_var = tk.StringVar(value='RT (B필름: 3⅓"x17")')
        self.material_combo = ttk.Combobox(left_frame, textvariable=self.material_var, values=['RT (B필름: 3⅓"x17")', 'RT (A필름: 3⅓"x12")', 'RT (A/2필름: 3⅓"x6")'], state="readonly")
        self.material_combo.pack(fill=tk.X, pady=5)
        
        self.dynamic_frame = ttk.LabelFrame(left_frame, text="4. 보정계수 조건 선택", padding=10)
        self.dynamic_frame.pack(fill=tk.X, pady=(10, 5))
        
        self.source_frame = ttk.Frame(self.dynamic_frame)
        ttk.Label(self.source_frame, text="• 방사선원 :", width=14).pack(side=tk.LEFT)
        self.source_var = tk.StringVar(value="Se-75 (1.0)")
        self.source_combo = ttk.Combobox(self.source_frame, textvariable=self.source_var, state="readonly")
        self.source_combo['values'] = ["Ir-192 또는 Se-75 (1.0)", "X-ray 발생장치 (1.3)"]
        self.source_combo.pack(side=tk.LEFT, fill=tk.X, expand=True)
        
        self.pipe_frame = ttk.Frame(self.dynamic_frame)
        ttk.Label(self.pipe_frame, text="• 관경(구경) :", width=14).pack(side=tk.LEFT)
        self.pipe_var = tk.StringVar()
        self.pipe_combo = ttk.Combobox(self.pipe_frame, textvariable=self.pipe_var, state="readonly")
        self.pipe_combo.pack(side=tk.LEFT, fill=tk.X, expand=True)
        
        self.thickness_frame = ttk.Frame(self.dynamic_frame)
        ttk.Label(self.thickness_frame, text="• 투과/모재두께 :", width=14).pack(side=tk.LEFT)
        self.thickness_var = tk.StringVar()
        self.thickness_combo = ttk.Combobox(self.thickness_frame, textvariable=self.thickness_var, state="readonly")
        self.thickness_combo.pack(side=tk.LEFT, fill=tk.X, expand=True)
        
        ttk.Label(left_frame, text="5. 실검사 물량 (RT: 매 / UT,PT: Meter)", font=("Arial", 11, "bold")).pack(anchor=tk.W, pady=(10, 5))
        self.quantity_var = tk.DoubleVar(value=10.0)
        ttk.Entry(left_frame, textvariable=self.quantity_var).pack(fill=tk.X, pady=5)
        
        rate_outer_frame = ttk.Frame(left_frame)
        rate_outer_frame.pack(fill=tk.X, pady=(15, 5))
        ttk.Label(rate_outer_frame, text="6. 적용 요율 (%)", font=("Arial", 11, "bold")).pack(anchor=tk.W, pady=(0, 5))
        
        rate_frame = ttk.Frame(rate_outer_frame)
        rate_frame.pack(fill=tk.X)
        ttk.Label(rate_frame, text="제경비율:").pack(side=tk.LEFT)
        self.overhead_rate_var = tk.DoubleVar(value=110.0)
        ttk.Entry(rate_frame, textvariable=self.overhead_rate_var, width=8).pack(side=tk.LEFT, padx=5)
        
        ttk.Label(rate_frame, text="기술료율:").pack(side=tk.LEFT, padx=(10, 0))
        self.tech_fee_rate_var = tk.DoubleVar(value=20.0)
        ttk.Entry(rate_frame, textvariable=self.tech_fee_rate_var, width=8).pack(side=tk.LEFT, padx=5)
        
        btn_frame = ttk.Frame(left_frame)
        btn_frame.pack(fill=tk.X, pady=15)
        
        ttk.Button(btn_frame, text="🧮 금액 계산하기", command=self.calculate, style="Secondary.TButton").pack(side=tk.TOP, expand=True, fill=tk.X, pady=2, ipady=4)
        ttk.Button(btn_frame, text="➕ 기록 목록에 추가", command=self.add_to_record, style="Primary.TButton").pack(side=tk.TOP, expand=True, fill=tk.X, pady=2, ipady=4)
        
        ttk.Label(left_frame, text="[ 단일 계산 결과 ]", font=("Arial", 11, "bold")).pack(anchor=tk.W, pady=(0, 5))
        self.result_text = tk.Text(left_frame, height=10, width=25, state=tk.DISABLED, font=("Consolas", 11), wrap=tk.WORD)
        self.result_text.pack(fill=tk.X, expand=False)
        
        # --- TAB 2: BILLING (계약 및 실비 정산 - 데이터 모델 즉시 초기화, 위젯은 탭 진입 시 지연 생성) ---
        self._init_billing_contract_state()

        
        # --- RIGHT FRAME (누적 테이블, TAB 1에 배치) ---
        bottom_frame = ttk.Frame(self.work_pane)
        self.work_pane.add(bottom_frame, stretch="always")
        
        filter_row = ttk.Frame(bottom_frame)
        filter_row.pack(fill=tk.X, pady=(0, 5))
        lbl_frame = ttk.Frame(filter_row)
        lbl_frame.pack(side=tk.LEFT)
        ttk.Label(lbl_frame, text="📅 월별 작업 기록 목록", font=('Malgun Gothic', 10, 'bold'), foreground='#1e293b').pack(side=tk.LEFT)
        
        ttk.Label(lbl_frame, text="기성청구 기간", font=('Malgun Gothic', 9, 'bold')).pack(side=tk.LEFT, padx=(12, 4))
        
        self.billing_start_date = tk.StringVar(value=datetime.now().strftime('%Y-%m-01'))
        self.billing_end_date = tk.StringVar(value=datetime.now().strftime('%Y-%m-%d'))
        
        try:
            self.ent_billing_start = DateEntry(lbl_frame, day=1, textvariable=self.billing_start_date, width=12, date_pattern='yyyy-mm-dd', locale='ko_KR', state='readonly', background='darkblue', foreground='white', borderwidth=2)
            self.ent_billing_start.pack(side=tk.LEFT)
        except Exception:
            self.ent_billing_start = ttk.Entry(lbl_frame, textvariable=self.billing_start_date, width=12)
            self.ent_billing_start.pack(side=tk.LEFT)
            
        ttk.Label(lbl_frame, text=" ~ ", font=('Malgun Gothic', 9, 'bold')).pack(side=tk.LEFT)
        
        try:
            self.ent_billing_end = DateEntry(lbl_frame, textvariable=self.billing_end_date, width=12, date_pattern='yyyy-mm-dd', locale='ko_KR', state='readonly', background='darkblue', foreground='white', borderwidth=2)
            self.ent_billing_end.pack(side=tk.LEFT)
        except Exception:
            self.ent_billing_end = ttk.Entry(lbl_frame, textvariable=self.billing_end_date, width=12)
            self.ent_billing_end.pack(side=tk.LEFT)
            
        ttk.Label(lbl_frame, text="종류", font=('Malgun Gothic', 9, 'bold')).pack(side=tk.LEFT, padx=(10, 4))
        self.cb_billing_type = ttk.Combobox(lbl_frame, width=7, state='readonly', values=['전체', 'PAUT', 'RT', 'MT', 'PT'])
        self.cb_billing_type.set('전체')
        self.cb_billing_type.pack(side=tk.LEFT, padx=(0, 4))

        ttk.Label(lbl_frame, text="시공업체", font=('Malgun Gothic', 9, 'bold')).pack(side=tk.LEFT, padx=(10, 4))
        self.cb_billing_site = ttk.Combobox(lbl_frame, width=14, state='readonly')
        self.cb_billing_site.pack(side=tk.LEFT, padx=(0, 4))

        ttk.Label(lbl_frame, text="구간", font=('Malgun Gothic', 9, 'bold')).pack(side=tk.LEFT, padx=(10, 4))
        self.cb_billing_section = ttk.Combobox(lbl_frame, width=12, state='readonly')
        self.cb_billing_section.pack(side=tk.LEFT, padx=(0, 4))

        ttk.Label(lbl_frame, text="라인", font=('Malgun Gothic', 9, 'bold')).pack(side=tk.LEFT, padx=(10, 4))
        self.cb_billing_line = ttk.Combobox(lbl_frame, width=24)
        self.cb_billing_line.pack(side=tk.LEFT, padx=(0, 4))

        self._history_mapping = {
            'company_to_sections': {}, 'company_section_to_lines': {}, 'section_to_lines': {},
            'all_companies': [], 'all_sections': [], 'all_lines': []
        }

        def _update_billing_lines(event=None):
            co = self.cb_billing_site.get().strip()
            sec = self.cb_billing_section.get().strip()
            ndt = self.cb_billing_type.get().strip().upper() if hasattr(self, 'cb_billing_type') else '전체'

            candidate_lines = set(get_lines_for_company_and_section(self._history_mapping, co, sec, ndt))
            this_type_lines = set()
            other_type_lines = set()

            for res in getattr(self, 'records', []):
                r_comp = str(res.get("company", "") or res.get("actual_company", "")).strip()
                r_sec = str(res.get("section", "")).strip()
                r_line = str(res.get("line", "")).strip()
                r_loc = str(res.get("loc", "")).strip()
                r_ndt = str(res.get("ndt_type", "")).strip().upper()

                target_l = r_line
                if not target_l and r_loc:
                    parts = [p.strip() for p in r_loc.split('/')]
                    if len(parts) >= 3:
                        target_l = parts[2].split(' ')[0]
                if not target_l:
                    continue

                if co and co not in ('전체', '(전체)', '전체 업체') and (r_comp != co and co not in r_loc):
                    continue
                if sec and sec not in ('전체', '(전체)', '전체 구간'):
                    if r_sec:
                        if r_sec != sec:
                            continue
                    elif f"/ {sec} /" not in r_loc and sec not in r_loc:
                        continue

                if ndt and ndt not in ('전체', '(전체)', '전체 종류'):
                    if ndt in r_ndt:
                        this_type_lines.add(target_l)
                    else:
                        other_type_lines.add(target_l)
                else:
                    this_type_lines.add(target_l)

            if ndt and ndt not in ('전체', '(전체)', '전체 종류'):
                candidate_lines.update(this_type_lines)
                candidate_lines.difference_update(other_type_lines - this_type_lines)
            else:
                candidate_lines.update(this_type_lines)

            lines = ['전체'] + sorted([l for l in candidate_lines if l])
            self.cb_billing_line['values'] = lines
            if self.cb_billing_line.get() not in lines:
                self.cb_billing_line.set('전체')
            self.filter_billing_tree()

        def _update_billing_sections(event=None):
            co = self.cb_billing_site.get().strip()
            ndt = self.cb_billing_type.get().strip().upper() if hasattr(self, 'cb_billing_type') else '전체'
            candidate_secs = set(get_sections_for_company(self._history_mapping, co, ndt))

            this_type_secs = set()
            other_type_secs = set()
            for res in getattr(self, 'records', []):
                r_comp = str(res.get("company", "") or res.get("actual_company", "")).strip()
                r_sec = str(res.get("section", "")).strip()
                r_loc = str(res.get("loc", "")).strip()
                r_ndt = str(res.get("ndt_type", "")).strip().upper()

                target_s = r_sec
                if not target_s and r_loc:
                    parts = [p.strip() for p in r_loc.split('/')]
                    if len(parts) >= 2:
                        target_s = parts[1].split(' ')[0]
                if not target_s:
                    continue

                if co and co not in ('전체', '(전체)', '전체 업체') and (r_comp != co and co not in r_loc):
                    continue

                if ndt and ndt not in ('전체', '(전체)', '전체 종류'):
                    if ndt in r_ndt:
                        this_type_secs.add(target_s)
                    else:
                        other_type_secs.add(target_s)
                else:
                    this_type_secs.add(target_s)

            if ndt and ndt not in ('전체', '(전체)', '전체 종류'):
                candidate_secs.update(this_type_secs)
                candidate_secs.difference_update(other_type_secs - this_type_secs)
            else:
                candidate_secs.update(this_type_secs)

            sections = ['전체'] + sorted([s for s in candidate_secs if s])
            self.cb_billing_section['values'] = sections
            if self.cb_billing_section.get() not in sections:
                self.cb_billing_section.set('전체')
            _update_billing_lines()

        def _on_billing_site_selected(event=None):
            _update_billing_sections()

        def _on_billing_section_selected(event=None):
            _update_billing_lines()

        def _on_billing_type_selected(event=None):
            _update_billing_sections()

        self._history_mtime = None
        def _populate_filter_options(event=None):
            try:
                hist_path = get_history_path()
                mtime = os.path.getmtime(hist_path) if os.path.exists(hist_path) else 0
                if not hasattr(self, '_history_mapping') or getattr(self, '_history_mtime', None) != mtime:
                    with open(hist_path, 'r', encoding='utf-8') as source:
                        history = json.load(source)
                    self._history_mapping = extract_company_section_line_mapping(history)
                    self._history_mtime = mtime
                sites = ['전체'] + self._history_mapping.get('all_companies', [])
            except (OSError, ValueError):
                sites = ['전체']
            self.cb_billing_site['values'] = sites
            if self.cb_billing_site.get() not in sites:
                self.cb_billing_site.set('전체')
            _update_billing_sections()

        self._line_filter_timer = None
        def _debounced_filter_line(e=None):
            if self._line_filter_timer:
                self.root.after_cancel(self._line_filter_timer)
            self._line_filter_timer = self.root.after(150, self.filter_billing_tree)

        self._refresh_billing_filter_combos = _populate_filter_options
        _populate_filter_options()
        self.cb_billing_site.bind('<Button-1>', _populate_filter_options)
        self.cb_billing_site.bind('<<ComboboxSelected>>', _on_billing_site_selected)
        self.cb_billing_section.bind('<<ComboboxSelected>>', _on_billing_section_selected)
        self.cb_billing_type.bind('<<ComboboxSelected>>', _on_billing_type_selected)
        self.cb_billing_line.bind('<<ComboboxSelected>>', lambda e: self.filter_billing_tree())
        self.cb_billing_line.bind('<Return>', lambda e: self.filter_billing_tree())
        self.cb_billing_line.bind('<KeyRelease>', _debounced_filter_line)
            
        management_row = ttk.Frame(bottom_frame)
        management_row.pack(fill=tk.X, pady=(0, 5))
        billing_actions = ttk.Frame(bottom_frame)
        ttk.Button(billing_actions, text="🔍 조회(일보 연동)", command=self.import_from_work_log, style="Primary.TButton").pack(side=tk.LEFT, padx=(0, 2))
        ttk.Button(billing_actions, text="📑 기성청구(엑셀)", command=self.export_to_excel, style="Action.TButton").pack(side=tk.LEFT, padx=2)
        ttk.Button(billing_actions, text="📊 구간/라인별 기성청구", command=self.open_section_line_billing_dialog, style="Primary.TButton").pack(side=tk.LEFT, padx=2)
        ttk.Button(management_row, text="🧹 기록 초기화", command=self.clear_records, style="Danger.TButton").pack(side=tk.RIGHT, padx=2)
        ttk.Button(management_row, text="🗑️ 선택 삭제", command=self.delete_selected_records, style="Danger.TButton").pack(side=tk.RIGHT, padx=2)
        ttk.Button(management_row, text="☑️ 전체 선택", command=self.select_all_records, style="Secondary.TButton").pack(side=tk.RIGHT, padx=2)
        billing_actions.pack(in_=management_row, side=tk.LEFT)

        def layout_billing_actions(event):
            required_width = lbl_frame.winfo_reqwidth() + billing_actions.winfo_reqwidth() + 4
            row = filter_row if event.width >= required_width else management_row
            if str(billing_actions.pack_info()["in"]) != str(row):
                billing_actions.pack_forget()
                billing_actions.pack(in_=row, side=tk.RIGHT if row is filter_row else tk.LEFT)

        filter_row.bind("<Configure>", layout_billing_actions, add="+")

        self.subtotal_var = tk.StringVar(value="[소계] PAUT: 0.0000 M  |  RT: 0 매  |  MT: 0.0000 M  |  총 공급가액: 0 원")
        subtotal_lbl = ttk.Label(bottom_frame, textvariable=self.subtotal_var, font=("Arial", 11, "bold"), foreground="blue")
        subtotal_lbl.pack(side=tk.BOTTOM, anchor=tk.E, pady=(5, 5))

        tree_container = ttk.Frame(bottom_frame)
        tree_container.pack(fill=tk.BOTH, expand=True)

        columns = ("date", "company", "loc", "type", "time", "mat", "qty", "unit", "unit_price", "total_amt")
        self.tree = ttk.Treeview(tree_container, columns=columns, show="headings", height=8)
        
        headers_text = {
            "date": "일자", "company": "업체명", "loc": "구간/위치", "type": "종류", "time": "형태",
            "mat": "자재", "qty": "실물량", "unit": "단위", "unit_price": "단가(원)", "total_amt": "공급가액(원)"
        }
        for col in columns:
            self.tree.heading(col, text=headers_text[col], anchor="center",
                              command=lambda c=col: self.treeview_sort_column(self.tree, c, False))
        
        default_widths = {
            "date": 90, "company": 100, "loc": 140, "type": 65, "time": 65, "mat": 100, 
            "qty": 70, "unit": 50,
            "unit_price": 95, "total_amt": 105
        }
        saved_widths = CONFIG.get("TREE_WIDTHS", {})
        
        anchors = {"loc": "w"}
        for col in columns:
            w = saved_widths.get(col, default_widths.get(col, 80))
            anchor = anchors.get(col, "center")
            self.tree.column(col, width=w, minwidth=35, anchor=anchor, stretch=False)
        
        tree_scroll = ttk.Scrollbar(tree_container, orient="vertical", command=self.tree.yview)
        tree_hscroll = ttk.Scrollbar(tree_container, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=tree_scroll.set, xscrollcommand=tree_hscroll.set)
        
        tree_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        tree_hscroll.pack(side=tk.BOTTOM, fill=tk.X)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        self.tree.bind('<<TreeviewSelect>>', self.on_tree_select)
        self.tree.bind('<Delete>', self.delete_selected_records)
        self.tree.bind('<BackSpace>', self.delete_selected_records)

        self.tree.tag_configure("tag_paut", background="#f0fdf4")
        self.tree.tag_configure("tag_rt", background="#faf5ff")
        self.tree.tag_configure("tag_mt", background="#fffbeb")
        self.tree.tag_configure("tag_pt", background="#f0f9ff")
        self.tree.tag_configure("tag_other", background="#ffffff")

        def save_billing_tree_widths(event=None):
            try:
                widths = {}
                for c in columns:
                    w = self.tree.column(c, 'width')
                    if w:
                        widths[c] = int(w)
                CONFIG["TREE_WIDTHS"] = widths
                save_config({"TREE_WIDTHS": widths})
            except Exception:
                pass
        self.tree.bind('<ButtonRelease-1>', save_billing_tree_widths, add='+')

        def _show_billing_tree_context_menu(event):
            item = self.tree.identify_row(event.y)
            if item:
                if item not in self.tree.selection():
                    self.tree.selection_set(item)
                menu = tk.Menu(self, tearoff=0)
                menu.add_command(label="🗑️ 선택 항목 삭제", command=self.delete_selected_records)
                menu.add_command(label="선택 반전 / 전체 선택", command=self.select_all_records)
                menu.add_separator()
                menu.add_command(label="📥 작업/감독일보에서 연동", command=self.import_from_work_log)
                menu.add_command(label="📊 구간/라인별 기성청구...", command=self.open_section_line_billing_dialog)
                menu.add_command(label="📑 기성청구 엑셀 출력", command=self.export_to_excel)
                menu.add_separator()
                menu.add_command(label="⚙️ NDT 단가 설정...", command=self.open_settings)
                try:
                    menu.tk_popup(event.x_root, event.y_root)
                finally:
                    menu.grab_release()

        self.tree.bind('<Button-3>', _show_billing_tree_context_menu)
        if hasattr(self, 'main_app') and hasattr(self.main_app, 'enable_tree_column_drag'):
            self.main_app.enable_tree_column_drag(self.tree, context_menu_handler=_show_billing_tree_context_menu)
        
        # 저장된 탭 영역(Sash) 너비 복원
        # 저장된 탭 영역(Sash) 너비 복원 (안정화 후 적용을 위한 타이머 방식)
        self._sash_timer = None
        def on_configure(event):
            if getattr(self, "_sash_restored", False):
                return
                
            if self._sash_timer:
                self.after_cancel(self._sash_timer)
                
            def do_restore():
                try:
                    sash_pos = int(CONFIG.get("SASH_POS", 450))
                    # 창이 완전히 렌더링 된 이후에 복원
                    self.work_pane.sash_place(0, sash_pos, 0)
                    self._sash_restored = True
                except:
                    pass
                    
            # 화면 크기 변경(Configure) 이벤트가 멈추고 200ms 뒤에 한 번만 실행
            self._sash_timer = self.after(200, do_restore)
                
        self.work_pane.bind("<Configure>", on_configure)
        
        # 마우스로 드래그해서 놓을 때 즉시 저장
        def save_sash_on_release(event):
            try:
                sash_x, _ = self.work_pane.sash_coord(0)
                CONFIG["SASH_POS"] = int(sash_x)
                save_config({"SASH_POS": int(sash_x)})
                print(f"[DEBUG] save_sash_on_release SUCCESS! Saved at {sash_x}")
            except Exception as e:
                print(f"[DEBUG] save_sash_on_release ERROR: {e}")
        self.work_pane.bind("<ButtonRelease-1>", save_sash_on_release)
                
        self.update_dynamic_ui()

    def open_equip_calculator(self, target_var):
        top = tk.Toplevel(self)
        top.title("장비손료 실비 정산 계산기")
        top.geometry("380x250")
        top.transient(self)
        top.grab_set()

        ttk.Label(top, text="[ 장비손료 산출식 : 계 * 장비투입일수 / 20 ]", font=("Arial", 10, "bold")).pack(pady=10)

        f = ttk.Frame(top)
        f.pack(fill=tk.BOTH, expand=True, padx=20)

        rt_rate = 396378
        ut_rate = 219790
        cr_rate = 1542240

        rt_days = tk.StringVar(value="0")
        ut_days = tk.StringVar(value="0")
        cr_days = tk.StringVar(value="0")
        
        total_var = tk.StringVar(value="0")

        def calc_total(*args):
            try:
                rt = float(rt_days.get() or 0)
                ut = float(ut_days.get() or 0)
                cr = float(cr_days.get() or 0)
                amt = int(rt_rate * rt / 20.0) + int(ut_rate * ut / 20.0) + int(cr_rate * cr / 20.0)
                total_var.set(f"{amt:,}")
            except:
                total_var.set("0")

        rt_days.trace_add("write", calc_total)
        ut_days.trace_add("write", calc_total)
        cr_days.trace_add("write", calc_total)

        ttk.Label(f, text="RT 투입일수:").grid(row=0, column=0, pady=5, sticky="w")
        ttk.Entry(f, textvariable=rt_days, width=10).grid(row=0, column=1, pady=5, padx=5)
        ttk.Label(f, text="일").grid(row=0, column=2, sticky="w")

        ttk.Label(f, text="UT 투입일수:").grid(row=1, column=0, pady=5, sticky="w")
        ttk.Entry(f, textvariable=ut_days, width=10).grid(row=1, column=1, pady=5, padx=5)
        ttk.Label(f, text="일").grid(row=1, column=2, sticky="w")

        ttk.Label(f, text="크롤러 투입일수:").grid(row=2, column=0, pady=5, sticky="w")
        ttk.Entry(f, textvariable=cr_days, width=10).grid(row=2, column=1, pady=5, padx=5)
        ttk.Label(f, text="일").grid(row=2, column=2, sticky="w")

        ttk.Label(f, text="합계 금액:").grid(row=3, column=0, pady=15, sticky="w")
        ttk.Label(f, textvariable=total_var, font=("Arial", 11, "bold"), foreground="blue").grid(row=3, column=1, columnspan=2, pady=15, sticky="w")

        def apply():
            try:
                val = int(total_var.get().replace(",", ""))
                target_var.set(val)
                top.destroy()
            except:
                pass

        btn_f = ttk.Frame(top)
        btn_f.pack(pady=10)
        ttk.Button(btn_f, text="적용", command=apply).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_f, text="취소", command=top.destroy).pack(side=tk.LEFT)

    def update_dynamic_ui(self, *args):
        ndt_type = self.ndt_type_var.get()
        if ndt_type == "PAUT":
            self.material_combo.config(values=["300A 이상", "250A", "200A", "150A-125A", "100A 이하"], state="readonly")
            if self.material_var.get() not in ["300A 이상", "250A", "200A", "150A-125A", "100A 이하"]:
                self.material_var.set("300A 이상")
        elif ndt_type == "RT":
            self.material_combo.config(values=['3 1/3 x 12"', '3 1/3 x 6"'], state="readonly")
            if self.material_var.get() not in ['3 1/3 x 12"', '3 1/3 x 6"']:
                self.material_var.set('3 1/3 x 12"')
        elif ndt_type == "MT":
            self.material_combo.config(values=["MT"], state="disabled")
            self.material_var.set("MT")
        elif ndt_type == "PT":
            self.material_combo.config(values=["PT"], state="disabled")
            self.material_var.set("PT")
            
        self.source_frame.pack_forget()
        self.pipe_frame.pack_forget()
        self.thickness_frame.pack_forget()

    def get_correction_factor(self):
        # 2026 단가계약은 고정 단가를 주로 사용하므로, 
        # 보정계수(source, pipe, thickness)가 별도로 지정되지 않으면 기본 1.0 적용.
        return 1.0

    def _do_calculate(self):
        date_str = self.date_var.get()
        company_str = self.company_var.get()
        loc_str = self.loc_var.get()
        ndt_type = self.ndt_type_var.get()
        work_time = self.work_time_var.get()
        material_type = self.material_var.get()
        qty = float(self.quantity_var.get())
        
        unit_str = "매" if ndt_type == "RT" else "M"
        
        overhead_rate = float(self.overhead_rate_var.get()) / 100.0
        tech_fee_rate = float(self.tech_fee_rate_var.get()) / 100.0
        
        corr = self.get_correction_factor()
        adjusted_qty = qty * corr
        
        key = f"{ndt_type}_{material_type}"
        loc_type = getattr(self, "loc_type_var", None)
        loc_type_val = loc_type.get() if loc_type else "열배관"

        costs = calculate_billing(
            quantity=qty,
            adjusted_quantity=adjusted_qty,
            material_key=key,
            ndt_type=ndt_type,
            location=loc_type_val,
            work_time=work_time,
            material_costs=MATERIAL_COST,
            labor_costs=LABOR_COST,
            overhead_rate=overhead_rate,
            technical_fee_rate=tech_fee_rate,
        )
        total_mat_cost = costs["mat_cost"]
        total_lab_cost = costs["lab_cost"]
        overhead_cost = costs["overhead"]
        tech_fee = costs["tech"]
        subtotal = costs["subtotal"]
        vat = costs["vat"]
        total_amount = costs["total_amount"]
        
        display_loc = f"[{loc_type_val}] {loc_str}".strip() if loc_str else f"[{loc_type_val}]"
        
        return {
            "date": date_str,
            "company": company_str,
            "loc": display_loc,
            "ndt_type": ndt_type,
            "work_time": work_time,
            "material_type": material_type,
            "qty": qty,
            "unit": unit_str,
            "corr": corr,
            "adjusted_qty": adjusted_qty,
            "unit_price": costs["unit_price"],
            "mat_cost": total_mat_cost,
            "lab_cost": total_lab_cost,
            "overhead": overhead_cost,
            "tech": tech_fee,
            "subtotal": subtotal,
            "vat": vat,
            "total_amount": total_amount
        }

    def calculate(self):
        try:
            res = self._do_calculate()
            self.result_text.config(state=tk.NORMAL)
            self.result_text.delete(1.0, tk.END)
            
            key = f"{res['ndt_type']}_{res['material_type']}"
            mat_unit = MATERIAL_COST.get(key, MATERIAL_COST.get(res['material_type'], 0))
            loc_type = getattr(self, "loc_type_var", None)
            loc_type_val = loc_type.get() if loc_type else "열배관"
            
            if loc_type_val in LABOR_COST:
                lab_unit = LABOR_COST[loc_type_val][res['work_time']].get(key, LABOR_COST[loc_type_val][res['work_time']].get(res['ndt_type'], 0))
            else:
                lab_unit = LABOR_COST.get(res['work_time'], {}).get(key, LABOR_COST.get(res['work_time'], {}).get(res['ndt_type'], 0))
            
            txt = (f"▶ [현재 입력값] 일자: {res['date']} | 구간: {res['loc']}\n"
                   f"▶ [적용 기준] 재료비 단가: {mat_unit:,}원 | 인건비 단가: {lab_unit:,}원\n"
                   f"▶ [공급 가액] {res['subtotal']:,} 원 (재료비 {res['mat_cost']:,} + 인건비 {res['lab_cost']:,} + 제경비 {res['overhead']:,} + 기술료 {res['tech']:,})\n"
                   f"▶ [최종 금액] 총 청구액 {res['total_amount']:,} 원 (부가세 {res['vat']:,}원 포함)\n")
            
            self.result_text.insert(tk.END, txt)
            self.result_text.config(state=tk.DISABLED)
            return res
        except ValueError:
            messagebox.showerror("입력 오류", "숫자를 정확히 입력해주세요.")
            return None

    def treeview_sort_column(self, tv, col, reverse):
        """기성 정산 테이블 컬럼 헤더 클릭 시 오름차순/내림차순 정렬"""
        l = [(tv.set(k, col), k) for k in tv.get_children('')]
        try:
            l.sort(key=lambda t: float(str(t[0]).replace(',', '').strip()) if str(t[0]).replace(',', '').strip() else 0, reverse=reverse)
        except (ValueError, TypeError):
            l.sort(reverse=reverse)
        for index, (val, k) in enumerate(l):
            tv.move(k, '', index)
        tv.heading(col, command=lambda: self.treeview_sort_column(tv, col, not reverse))

    def on_tree_select(self, event):
        selected_items = self.tree.selection()
        if not selected_items:
            return
            
        item = selected_items[0]
        tags = self.tree.item(item, 'tags')
        try:
            idx = int(tags[0]) if tags else self.tree.index(item)
        except (ValueError, IndexError):
            idx = self.tree.index(item)
        
        if idx < 0 or idx >= len(self.records):
            return
            
        res = self.records[idx]
        key = f"{res['ndt_type']}_{res['material_type']}"
        mat_unit = MATERIAL_COST.get(key, MATERIAL_COST.get(res['material_type'], 0))
        
        if "[플랜트(관리소)]" in res['loc']:
            loc_type_val = "플랜트(관리소)"
        else:
            loc_type_val = "열배관"
            
        if loc_type_val in LABOR_COST:
            lab_unit = LABOR_COST[loc_type_val].get(res['work_time'], {}).get(key, LABOR_COST[loc_type_val].get(res['work_time'], {}).get(res['ndt_type'], 0))
        else:
            lab_unit = LABOR_COST.get(res['work_time'], {}).get(key, LABOR_COST.get(res['work_time'], {}).get(res['ndt_type'], 0))
        
        txt = (f"▶ [선택된 기록] 일자: {res['date']} | 구간: {res['loc']}\n"
               f"▶ [적용 기준] 재료비 단가: {mat_unit:,}원 | 인건비 단가: {lab_unit:,}원\n"
               f"▶ [공급 가액] {res['subtotal']:,} 원 (재료비 {res['mat_cost']:,} + 인건비 {res['lab_cost']:,} + 제경비 {res['overhead']:,} + 기술료 {res['tech']:,})\n"
               f"▶ [최종 금액] 총 청구액 {res['total_amount']:,} 원 (부가세 {res['vat']:,}원 포함)\n")
        
        self.result_text.config(state=tk.NORMAL)
        self.result_text.delete(1.0, tk.END)
        self.result_text.insert(tk.END, txt)
        self.result_text.config(state=tk.DISABLED)

    def _work_log_rows(self, history, start, end, company_filter='전체',
                       section_filter='전체', line_filter='전체'):
        from site_apps.central.src.services.billing_work_log_import import build_work_log_billing_records
        return build_work_log_billing_records(
            history, start, end, material_costs=MATERIAL_COST, labor_costs=LABOR_COST,
            contracts=self.contract_vars, location=self.loc_type_var.get(),
            overhead_rate=float(self.overhead_rate_var.get()) / 100,
            technical_fee_rate=float(self.tech_fee_rate_var.get()) / 100,
            company_filter=company_filter, section_filter=section_filter, line_filter=line_filter)

    def show_claims(self):
        window = tk.Toplevel(self)
        window.title("회차별 청구 이력")
        window.geometry(f"{min(1320, window.winfo_screenwidth()-60)}x{min(740, window.winfo_screenheight()-100)}")
        window.minsize(640, 380)
        header = ttk.Frame(window, padding=10)
        header.pack(fill="x")
        ttk.Button(header, text="이전 회차 마감 백업 등록 (.ndt)",
                   command=lambda: self.register_claim_backup(window)).pack(side="right")
        ttk.Label(header, text=f"청구 완료   {len(self.claims)}개 회차 · {sum(map(len, self.claims.values()))}건",
                  font=("맑은 고딕", 11, "bold")).pack(side="left")
        table = ttk.Frame(window, padding=(10, 0, 10, 8))
        table.pack(fill="both", expand=True)
        table.columnconfigure(0, weight=1)
        table.rowconfigure(0, weight=1)
        columns = ("회차", "작업일", "업체", "위치", "구간", "라인번호", "공사구분", "검사", "규격", "근무", "수량", "단위")
        view = ttk.Treeview(table, columns=columns, show="headings", selectmode="browse")
        for name, width in zip(columns, (58, 100, 125, 74, 95, 236, 116, 64, 120, 60, 100, 50)):
            view.heading(name, text=name)
            view.column(name, width=width, minwidth=width, stretch=name == "라인번호",
                        anchor="e" if name == "수량" else "w" if name in ("업체", "라인번호") else "center")
        view.grid(row=0, column=0, sticky="nsew")
        for orient, pos, sticky in (("vertical", (0, 1), "ns"), ("horizontal", (1, 0), "ew")):
            bar = ttk.Scrollbar(table, orient=orient, command=view.yview if orient == "vertical" else view.xview)
            bar.grid(row=pos[0], column=pos[1], sticky=sticky)
            if orient == "vertical":
                view.configure(yscrollcommand=bar.set)
            else:
                view.configure(xscrollcommand=bar.set)
        view.tag_configure("stripe", background="#eef5fc")
        for number, items in sorted(self.claims.items(), key=lambda pair: int(pair[0])):
            for index, item in enumerate(sorted(items, key=lambda entry: entry["key"][0])):
                view.insert("", "end", values=(f"제{number}회", *claim_display(item)),
                            tags=("stripe",) if index % 2 else ())
        for title, conflicts in (("감독일보 예상액 제외", getattr(self, "_log_conflicts", [])),
                                 ("현재 목록 중복 의심", split_claims(self.records, self.claims)[1])):
            if conflicts:
                box = ttk.LabelFrame(window, text=f"{title} · {len(conflicts)}건")
                box.pack(fill="x", padx=10, pady=4)
                lines = tk.Text(box, height=4, wrap="word")
                scroll = ttk.Scrollbar(box, command=lines.yview)
                scroll.pack(side="right", fill="y")
                lines.configure(yscrollcommand=scroll.set)
                lines.pack(fill="x")
                lines.insert("end", "\n".join(conflicts))
                lines.configure(state="disabled")

    def register_claim_backup(self, window):
        path = filedialog.askopenfilename(parent=window, filetypes=[("NDT", "*.ndt")])
        if not path:
            return
        try:
            with open(path, encoding="utf-8-sig") as source:
                data = json.load(source)
            number = int(data["round"])
            rows = data["records"]
            if "transfer_indices" in data:
                rows = [rows[i] for i in data["transfer_indices"]]
            if not 0 < number < self.round_var.get() or str(number) in self.claims or not rows:
                raise ValueError("등록되지 않은 이전 회차의 마감 기록을 선택하세요.")
            if self.get_int(self.total_contract_var) != int(data["total_amt"]["contract"]):
                raise ValueError("계약 총액이 다릅니다.")
            items = claim_snapshot(rows)
            if number == 1 and self.round_var.get() == 2 and not matches_previous_claim(rows, self.contract_vars):
                raise ValueError("제1회 백업의 항목별 수량·금액이 전회 누계와 다릅니다.")
            if split_claims(rows, self.claims)[1]:
                raise ValueError("이미 등록된 작업이 포함된 백업입니다.")
            dates = sorted(item["key"][0] for item in items)
            if not messagebox.askyesno("청구 이력 등록",
                    f"제{number}회 {dates[0]} ~ {dates[-1]} 총 {len(rows)}건\n"
                    "백업 전체가 실제 청구된 작업입니까? 일부만 이월한 백업은 취소하세요.\n"
                    "전회 총액과 수량은 유지하고 이후 조회에서 이 작업을 제외합니다.",
                    parent=window, default=messagebox.NO):
                return
            self.claims[str(number)] = items
            if not self.save_billing_records():
                del self.claims[str(number)]
                return
            window.destroy()
            self._refresh_progress()
            self.show_claims()
        except (OSError, ValueError, KeyError, IndexError, AttributeError, TypeError, ArithmeticError) as exc:
            messagebox.showerror("이력 등록 실패", str(exc), parent=window)

    def import_from_work_log(self):
        try:
            history_path = get_history_path()
            with open(history_path, 'r', encoding='utf-8') as source:
                history = json.load(source)
            start = self.billing_start_date.get().strip()
            end = self.billing_end_date.get().strip()
            location = self.loc_type_var.get()
            company_filter = self.cb_billing_site.get().strip() or '전체'
            section_filter = getattr(self, 'cb_billing_section', None).get().strip() if hasattr(self, 'cb_billing_section') else '전체'
            line_filter = getattr(self, 'cb_billing_line', None).get().strip() if hasattr(self, 'cb_billing_line') else '전체'
            prepared = self._work_log_rows(history, start, end, company_filter, section_filter, line_filter)
            prepared, conflicts = split_claims(prepared, self.claims)
            if conflicts:
                messagebox.showwarning("기청구 작업 제외", f"중복 의심 {len(conflicts)}건 제외 · 신규 {len(prepared)}건\n"
                    + "\n".join(conflicts[:8]) + "\n회차별 기록은 기성 계약관리 → 청구 이력에서 확인하세요.")
                if not prepared:
                    return
            if not prepared:
                messagebox.showinfo('작업/감독일보 연동', '조회 기간에 저장된 검사결과가 없습니다.')
                return
            if not messagebox.askyesno(
                '작업/감독일보 연동',
                f'{start} ~ {end}\n저장된 작업/감독일보 기준 {len(prepared)}건을 가져옵니다.\n'
                f'적용 구분: {location}\n기존 기성 작업기록은 교체됩니다.\n\n'
                '일보를 수정했다면 먼저 해당 탭에서 자동 집계 및 저장을 눌러 주세요.\n진행하시겠습니까?'
            ):
                return
            # Finish validation/calculation before replacing any existing data.
            self.records = prepared
            if not self.save_billing_records():
                return
            self.load_billing_records()
            messagebox.showinfo('연동 완료', f'작업/감독일보의 업체·구간·라인별 {len(prepared)}건을 연동했습니다.')
        except Exception as error:
            messagebox.showerror('연동 오류', f'작업/감독일보 연동 중 오류가 발생했습니다: {error}')

    def import_from_daily_db(self):
        # Compatibility for older callbacks; the billing source is now the work log.
        return self.import_from_work_log()

    def _inspection_supply(self, records, history=None):
        if history is None and records:
            with open(get_history_path(), 'r', encoding='utf-8') as source:
                history = json.load(source)
            if not isinstance(history, dict) or any(not isinstance(day, dict) for day in history.values()):
                raise ValueError("작업일보 이력 형식이 올바르지 않습니다.")
        return applied_inspection_supply(build_company_summaries(records, history or {}, self.contract_vars))

    def _save_log_start(self):
        self._refresh_progress()
        if self._log_supply is None:
            return
        candidate = deepcopy(self._billing_base)
        state = candidate.setdefault("BILLING_STATE", {})
        if state.get("round", 1) != self.round_var.get():
            messagebox.showwarning("저장 보류", "저장된 기성 회차를 먼저 확인하세요.")
            return
        state["forecast_start"] = self.forecast_start.get().strip()
        try:
            saved = save_config({"BILLING_STATE": state}, expected=self._billing_base)
            self._billing_base = deepcopy(saved)
            CONFIG["BILLING_REVISION"] = saved["BILLING_REVISION"]
        except (OSError, RuntimeError, ValueError) as exc:
            messagebox.showerror("시작일 저장 실패", f"{exc}\n입력한 시작일은 화면에 유지됩니다. 최신 이력을 확인하세요.")
            return
        CONFIG["BILLING_STATE"] = state
        messagebox.showinfo("시작일 저장", "감독일보 예상 기성 시작일을 저장했습니다.")

    def _refresh_log_forecast(self):
        self._log_supply = None
        self._log_conflicts = []
        start = self.forecast_start.get().strip()
        if not start:
            self.log_period.configure(text="달력에서 금회 시작일을 선택하세요.")
            return
        try:
            datetime.strptime(start, "%Y-%m-%d")
            with open(get_history_path(), encoding="utf-8") as source:
                history = json.load(source)
            end = max(history, default=start)
            rows = self._work_log_rows(history, start, max(start, end))
            rows, self._log_conflicts = split_claims(rows, self.claims)
            self._log_supply = self._inspection_supply(rows, history)
            period = f"{start} ~ {end}" if end >= start else f"{start} 이후 실적 없음"
            self.log_period.configure(text=f"{period} · {self.loc_type_var.get()} · 전체 업체 {len(rows)}건"
                                      f" · 기청구 의심 {len(self._log_conflicts)}건 제외")
        except (OSError, ValueError, TypeError, AttributeError, ArithmeticError, tk.TclError, KeyError) as exc:
            self.log_period.configure(text=f"감독일보 확인 필요 · {exc}")

    def _schedule_progress_review(self, *_):
        if not getattr(self, '_review_pending', False):
            self._review_pending = True
            self.after_idle(self._refresh_progress)

    def _refresh_progress(self, event=None):
        self._review_pending = False
        if hasattr(self, 'log_period'):
            self._refresh_log_forecast()
        self._possible_duplicate = False
        try:
            self._claim_overlap = split_claims(self.records, self.claims)[1]
            self._possible_duplicate = bool(self._claim_overlap) or (
                self.round_var.get() > 1 and not self.claims and matches_previous_claim(self.records, self.contract_vars))
            self._inspection_amount = self._inspection_supply(self.records)
        except (OSError, ValueError, TypeError, AttributeError, ArithmeticError, tk.TclError):
            self._inspection_amount = None
        if self._possible_duplicate and not self._claim_overlap:
            self.duplicate_button.pack(side=tk.RIGHT, padx=4)
        else:
            self.duplicate_button.pack_forget()
        self._display_progress()

    def _display_progress(self, *_):
        contract = self.get_int(self.total_contract_var)
        previous = self.get_int(self.total_prev_var)
        error = ""
        if contract <= 0:
            error = "계약 총액을 입력하세요"
        elif self._inspection_amount is None:
            error = "작업일보 확인 필요"
        try:
            expenses = sum(item["curr"].get() for item in self.exp_vars.values())
        except tk.TclError:
            error = "금회 경비 확인 필요"
        if hasattr(self, 'log_amount'):
            self.log_amount.configure(text="")
            self.log_details.configure(text="")
            if self._log_supply is not None and error != "금회 경비 확인 필요":
                amount = self._log_supply + expenses
                cumulative = previous + amount
                self.log_amount.configure(text=f"금회 예상 공급가액  {amount:,}원")
                details = f"검사비 {self._log_supply:,}원 + 경비 {expenses:,}원\n예상 누계 {cumulative:,}원"
                if contract > 0:
                    details += f" ({cumulative / contract:.2%})\n예상 잔여 계약금액 {contract - cumulative:,}원"
                self.log_details.configure(text=details)
        if error:
            self.progress_rates.configure(text=error)
            self.progress_bar.configure(value=0)
            self.progress_balance.configure(text="")
            return
        forecast = previous + self._inspection_amount + expenses
        if self._possible_duplicate:
            self.progress_rates.configure(text=f"전회 확정 {previous / contract:.2%}   금회 중복 확인 필요", foreground="#b42318")
            self.progress_bar.configure(value=max(0, min(100, previous / contract * 100)))
            self.progress_balance.configure(text=f"전회 기준 잔액\n{contract - previous:,}원", foreground="#1458a0")
            return
        remaining = contract - forecast
        rate = forecast / contract
        color = "#b42318" if remaining < 0 else "#1458a0"
        self.progress_rates.configure(
            text=f"전회 확정 {previous / contract:.2%}    금회 목록 기준 {rate:.2%}", foreground=color)
        self.progress_bar.configure(value=max(0, min(100, rate * 100)))
        label = "계약 초과" if remaining < 0 else "잔여 계약금액"
        self.progress_balance.configure(text=f"{label}\n{abs(remaining):,}원", foreground=color)

    def update_qty_summary(self):
        if hasattr(self, 'progress_rates'):
            self._refresh_progress()
        for k in self.contract_vars:
            self.contract_vars[k]["curr_qty"].set("0")
            
        total_paut = 0.0
        total_rt = 0.0
        total_mt = 0.0
        total_pt = 0.0
        total_amt = grouped_supply_amount(self.records, self.contract_vars)
        grouped = grouped_billing_totals(self.records, self.contract_vars)
            
        for rec in self.records:
            qty = float(rec.get("qty", 0.0))
            ndt_type = str(rec.get("ndt_type", "")).upper()
            
            if "PAUT" in ndt_type or "UT" in ndt_type:
                total_paut += qty
            elif "RT" in ndt_type:
                total_rt += qty
            elif "MT" in ndt_type:
                total_mt += qty
            elif "PT" in ndt_type:
                total_pt += qty
                
            
            loc = "플랜트(관리소)" if "관리소" in rec["loc"] or "플랜트" in rec.get("loc_type", rec["loc"]) else "열배관"
            t_time = rec.get("work_time", "일반")
            mat = ""
            mat = f"{rec['ndt_type']}_{rec['material_type']}"
                
            if mat:
                key = f"{loc}_{t_time}_{mat}"
                if key in self.contract_vars:
                    new_val = grouped[key]['qty']
                    self.contract_vars[key]["curr_qty"].set(f"{int(new_val):,}" if float(new_val).is_integer() else f"{new_val:,.4f}")
                    
        if hasattr(self, 'subtotal_var'):
            summary_parts = []
            if total_paut > 0:
                summary_parts.append(f"PAUT: {total_paut:,.4f} M")
            if total_rt > 0:
                summary_parts.append(f"RT: {int(total_rt):,} 매")
            if total_mt > 0:
                summary_parts.append(f"MT: {total_mt:,.4f} M")
            if total_pt > 0:
                summary_parts.append(f"PT: {total_pt:,.4f} M")
            summary_text = "  |  ".join(summary_parts) if summary_parts else "물량 없음"
            self.subtotal_var.set(f"[소계] {summary_text}  |  총 공급가액: {total_amt:,} 원")
                    
        self.export_billing_data()

    def export_billing_data(self):
        try:
            import json
            import os
            from site_apps.central.src.data_sync import get_business_data_dir
            data_dir = get_business_data_dir()
            os.makedirs(data_dir, exist_ok=True)
            export_path = os.path.join(data_dir, 'billing_export.json')
            
            export_data = {}
            for key, var_dict in self.contract_vars.items():
                c_qty = self.get_float(var_dict["c_qty"])
                p_qty = self.get_float(var_dict["p_qty"])
                cur_qty = self.get_float(var_dict["curr_qty"])
                export_data[key] = {
                    "contract_qty": c_qty,
                    "prev_qty": p_qty,
                    "current_qty": cur_qty
                }
            with open(export_path, 'w', encoding='utf-8') as f:
                json.dump(export_data, f, ensure_ascii=False, indent=4)
        except Exception as e:
            print(f"Failed to export billing data: {e}")

    def add_to_record(self, auto_save=True):
        res = self.calculate()
        if res:
            self.records.append(res)
            self.filter_billing_tree()
            self.update_qty_summary()
            if auto_save:
                self.save_billing_records()
            
    def clear_records(self):
        self.records = []
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.update_qty_summary()
        self.save_billing_records()
        
    def select_all_records(self, event=None):
        for item in self.tree.get_children():
            self.tree.selection_add(item)
            
    def delete_selected_records(self, event=None):
        selected_items = self.tree.selection()
        if not selected_items:
            if event is None: # 버튼 클릭으로 호출된 경우에만 경고창
                messagebox.showwarning("선택 오류", "삭제할 항목을 먼저 선택해주세요.")
            return
            
        if not messagebox.askyesno("선택 삭제", f"선택한 {len(selected_items)}개의 기록을 영구히 삭제하시겠습니까?"):
            return
            
        indices = []
        for item in selected_items:
            tags = self.tree.item(item, 'tags')
            try:
                indices.append(int(tags[0]) if tags else self.tree.index(item))
            except (ValueError, IndexError):
                indices.append(self.tree.index(item))
        for i in sorted(set(indices), reverse=True):
            if 0 <= i < len(self.records):
                self.records.pop(i)
            
        self.filter_billing_tree()
        self.update_qty_summary()
        self.save_billing_records()
            
    def review_previous_claim(self):
        self._refresh_progress()
        if not self._possible_duplicate:
            return
        dates = sorted(str(row.get("date", "")) for row in self.records)
        if not messagebox.askyesno(
                "전회 중복 확인",
                f"{dates[0]} ~ {dates[-1]} 총 {len(self.records)}건의 항목별 수량과 금액이 전회 누계와 같습니다.\n"
                "모두 이미 청구한 기록이라면 백업 후 금회 목록 전체를 비우시겠습니까?\n"
                "회차, 전회 누계, 경비와 원본 작업일보는 유지됩니다.",
                default=messagebox.NO):
            return
        if self._backup_before_reset():
            self.clear_records()

    def carry_over_round(self):
        selected_items = self.tree.selection()
        selected_indices = []
        if selected_items:
            for item in selected_items:
                tags = self.tree.item(item, 'tags')
                try:
                    selected_indices.append(int(tags[0]) if tags else self.tree.index(item))
                except (ValueError, TypeError):
                    selected_indices.append(self.tree.index(item))
            selected_indices = sorted({i for i in selected_indices if 0 <= i < len(self.records)})
            if not selected_indices:
                messagebox.showwarning("이월 취소", "선택한 작업 기록을 찾을 수 없습니다.")
                return
            target_records = [self.records[i] for i in selected_indices]
            msg = f"선택한 {len(target_records)}개의 작업 기록만 '전회'로 누적하고 지우시겠습니까?\n(선택되지 않은 기록은 남습니다.)"
        else:
            target_records = self.records
            msg = "선택된 항목이 없습니다.\n전체 기록(금회 물량/금액 전체)을 '전회'로 누적하고 초기화하시겠습니까?"

        expense_keys = ("equip", "safety", "travel", "print", "liability")
        try:
            conflicts = split_claims(target_records, self.claims)[1]
            if conflicts:
                messagebox.showwarning("이월 중단", "\n".join(conflicts[:8]))
                return
            if self.round_var.get() > 1 and not self.claims and matches_previous_claim(target_records, self.contract_vars):
                messagebox.showwarning("이월 중단", "전회 누계와 수량·금액이 같습니다. 전회 중복 여부를 확인하세요.")
                return
            inspection_supply = self._inspection_supply(target_records)
            grouped = grouped_billing_totals(target_records, self.contract_vars)
            expenses = sum(self.exp_vars[k]["curr"].get() for k in expense_keys)
            current_supply = inspection_supply + expenses
            if not target_records and not expenses:
                messagebox.showwarning("이월 중단", "이월할 금회 기록과 경비가 없습니다.")
                return
        except (OSError, ValueError, TypeError, AttributeError, ArithmeticError) as error:
            messagebox.showerror("이월 취소", f"확정 공급가액을 계산할 수 없어 이월을 중단합니다.\n{error}")
            return

        msg += (
            f"\n\n이월할 공급가액(부가세 별도): {current_supply:,}원"
            "\n최종 기성청구서의 금회 공급가액과 일치하는지 확인해 주세요."
            "\n이월 전에 현재 상태를 .ndt 파일로 저장합니다."
        )
            
        if not messagebox.askyesno("다음 회차로 이월", msg):
            return
            
        if not self._backup_before_reset(selected_indices if selected_items else list(range(len(self.records)))):
            return
        self._apply_round_transfer(grouped, expense_keys, current_supply, selected_items, selected_indices)

    def _backup_before_reset(self, transfer_indices=None):
        current_round = self.round_var.get()
        default_backup_name = f"제{current_round}회_마감기록_{datetime.now().strftime('%Y%m%d_%H%M')}.ndt"
        filepath = filedialog.asksaveasfilename(defaultextension=".ndt", initialfile=default_backup_name, filetypes=[("NDT Project", "*.ndt")], title="[안전장치] 이월 전 현재 상태 백업 저장")
        
        if not filepath:
            messagebox.showwarning("이월 취소", "저장이 취소되어 이월 작업을 중단합니다.")
            return
            
        try:
            data = {
                "round": self.round_var.get(),
                "forecast_start": self.forecast_start.get(),
                "claims": self.claims,
                "records": self.records,
                "contract": {
                    t: {
                        "c_qty": self.get_float(v["c_qty"]),
                        "contract": self.get_int(v["contract"]),
                        "p_qty": self.get_float(v["p_qty"]),
                        "prev": self.get_int(v["prev"])
                    } for t, v in self.contract_vars.items()
                },
                "expenses": {
                    "equip": self.exp_vars["equip"]["curr"].get(),
                    "equip_budget": self.get_int(self.exp_vars["equip"]["budget"]),
                    "equip_prev": self.get_int(self.exp_vars["equip"]["prev"]),
                    "safety": self.exp_vars["safety"]["curr"].get(),
                    "safety_budget": self.get_int(self.exp_vars["safety"]["budget"]),
                    "safety_prev": self.get_int(self.exp_vars["safety"]["prev"]),
                    "travel": self.exp_vars["travel"]["curr"].get(),
                    "travel_budget": self.get_int(self.exp_vars["travel"]["budget"]),
                    "travel_prev": self.get_int(self.exp_vars["travel"]["prev"]),
                    "print": self.exp_vars["print"]["curr"].get(),
                    "print_budget": self.get_int(self.exp_vars["print"]["budget"]),
                    "print_prev": self.get_int(self.exp_vars["print"]["prev"]),
                    "liability": self.exp_vars["liability"]["curr"].get(),
                    "liability_budget": self.get_int(self.exp_vars["liability"]["budget"]),
                    "liability_prev": self.get_int(self.exp_vars["liability"]["prev"])
                }
            }
            data["total_amt"] = {"contract": self.get_int(self.total_contract_var), "prev": self.get_int(self.total_prev_var)}
            if transfer_indices is not None:
                data["transfer_indices"] = transfer_indices
            with open(filepath, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=4)
        except Exception as e:
            messagebox.showerror("저장 오류", f"저장 중 오류가 발생하여 이월을 중단합니다: {e}")
            return
            
        return True

    def _apply_round_transfer(self, grouped, expense_keys, current_supply, selected_items, selected_indices):
        previous_state = self._capture_billing_state()
        closing = [self.records[i] for i in selected_indices] if selected_items else self.records
        self.claims.setdefault(str(self.round_var.get()), []).extend(claim_snapshot(closing))
        full_round = not selected_items or len(selected_indices) == len(self.records)
        dates = [row.get('date') for row in self.records]
        if full_round and dates and all(dates):
            try:
                self.forecast_start.set((datetime.fromisoformat(max(dates)) + timedelta(days=1)).strftime('%Y-%m-%d'))
            except (ValueError, TypeError, OverflowError):
                self.forecast_start.set('')
        else:
            self.forecast_start.set('')
        for cat, v in self.contract_vars.items():
            p_qty = self.get_float(v["p_qty"])
            p_amt = self.get_int(v["prev"])
            c_qty = grouped.get(cat, {}).get('qty', 0)
            cur_amt = grouped.get(cat, {}).get('amount', 0)
            new_p_qty = p_qty + c_qty
            formatted_qty = f"{int(new_p_qty):,}" if float(new_p_qty).is_integer() else f"{new_p_qty:,.4f}"
            v["p_qty"].set(formatted_qty)
            v["prev"].set(f"{p_amt + cur_amt:,}")
            
        for k in expense_keys:
            p = self.get_int(self.exp_vars[k]["prev"])
            c = self.exp_vars[k]["curr"].get()
            self.exp_vars[k]["prev"].set(f"{p + c:,}")
            self.exp_vars[k]["curr"].set(0)
        
        prev_total = self.get_int(self.total_prev_var)
        self.total_prev_var.set(f"{prev_total + current_supply:,}")

        if selected_items:
            for idx in reversed(selected_indices):
                del self.records[idx]
        else:
            self.records = []
        self.filter_billing_tree()
        self.update_qty_summary()
            
        self.round_var.set(self.round_var.get() + 1)
        self._schedule_progress_review()
        if not self.save_billing_records():
            self._restore_billing_state(previous_state)
            self.update_qty_summary()
            return
        messagebox.showinfo("이월 완료", f"제 {self.round_var.get()} 회차 기성으로 이월되었습니다.")
            
    def _project_snapshot(self):
            data = {
                "round": self.round_var.get(),
                "forecast_start": self.forecast_start.get(),
                "claims": self.claims,
                "records": self.records,
                "contract": {
                    t: {
                        "c_qty": self.get_float(v["c_qty"]),
                        "contract": self.get_int(v["contract"]),
                        "p_qty": self.get_float(v["p_qty"]),
                        "prev": self.get_int(v["prev"])
                    } for t, v in self.contract_vars.items()
                },
                "expenses": {
                    "equip": self.exp_vars["equip"]["curr"].get(),
                    "equip_budget": self.get_int(self.exp_vars["equip"]["budget"]),
                    "equip_prev": self.get_int(self.exp_vars["equip"]["prev"]),
                    "safety": self.exp_vars["safety"]["curr"].get(),
                    "safety_budget": self.get_int(self.exp_vars["safety"]["budget"]),
                    "safety_prev": self.get_int(self.exp_vars["safety"]["prev"]),
                    "travel": self.exp_vars["travel"]["curr"].get(),
                    "travel_budget": self.get_int(self.exp_vars["travel"]["budget"]),
                    "travel_prev": self.get_int(self.exp_vars["travel"]["prev"]),
                    "print": self.exp_vars["print"]["curr"].get(),
                    "print_budget": self.get_int(self.exp_vars["print"]["budget"]),
                    "print_prev": self.get_int(self.exp_vars["print"]["prev"]),
                    "liability": self.exp_vars["liability"]["curr"].get(),
                    "liability_budget": self.get_int(self.exp_vars["liability"]["budget"]),
                    "liability_prev": self.get_int(self.exp_vars["liability"]["prev"])
                }
            }
            data["total_amt"] = {"contract": self.get_int(self.total_contract_var), "prev": self.get_int(self.total_prev_var)}
            return data

    def save_project(self):
        try:
            filepath = filedialog.asksaveasfilename(defaultextension=".ndt", filetypes=[("NDT Project", "*.ndt")], title="작업 저장하기")
            if not filepath: return
            data = self._project_snapshot()
            with open(filepath, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=4)
            messagebox.showinfo("저장 완료", "작업이 성공적으로 저장되었습니다.")
        except Exception as e:
            messagebox.showerror("오류", f"저장 중 오류가 발생했습니다: {e}")

    def auto_load_contract_qty(self):
        # 강제로 소스코드의 완벽한 마스터 물량(DEFAULT_CONFIG)을 불러오도록 수정
        contract_qtys = DEFAULT_CONFIG.get("CONTRACT_QTY", {})
        
        debug_msg = []
        updated_count = 0
        
        for loc in contract_qtys:
            for t_time in contract_qtys[loc]:
                if isinstance(contract_qtys[loc][t_time], dict):
                    for mat, val in contract_qtys[loc][t_time].items():
                        key = f"{loc}_{t_time}_{mat}"
                        if key in self.contract_vars:
                            formatted = f"{int(val):,}" if float(val).is_integer() else f"{float(val):,.2f}"
                            self.contract_vars[key]["c_qty"].set(formatted)
                            updated_count += 1
                            if updated_count <= 3:
                                debug_msg.append(f"{key}: {formatted}")
                            
                            # Recalculate unit cost dynamically based on latest config and UI rates
                            try:
                                lab_unit = LABOR_COST[loc][t_time].get(mat, 0)
                                mat_unit = MATERIAL_COST.get(mat, 0)
                                oh = int(lab_unit * float(self.overhead_rate_var.get()) / 100.0)
                                tech = int((lab_unit + oh) * float(self.tech_fee_rate_var.get()) / 100.0)
                                unit_cost = mat_unit + lab_unit + oh + tech
                                
                                self.contract_vars[key]["c_price"] = unit_cost
                                self.contract_vars[key]["c_price_var"].set(f"{int(unit_cost):,}")
                            except Exception as e:
                                unit_cost = self.contract_vars[key].get("c_price", 0)
                                self.contract_vars[key].get("c_price_var", tk.StringVar()).set(f"{int(unit_cost):,}")
                                
                            amt = float(val) * unit_cost
                            self.contract_vars[key]["contract"].set(f"{int(amt):,}")
                else:
                    # Backward compatibility if config.json hasn't been updated or has old format
                    mat = t_time
                    val = contract_qtys[loc][t_time]
                    key = f"{loc}_일반_{mat}"
                    if key in self.contract_vars:
                        formatted = f"{int(val):,}" if float(val).is_integer() else f"{float(val):,.2f}"
                        self.contract_vars[key]["c_qty"].set(formatted)
                        try:
                            lab_unit = LABOR_COST[loc]["일반"].get(mat, 0)
                            mat_unit = MATERIAL_COST.get(mat, 0)
                            oh = int(lab_unit * float(self.overhead_rate_var.get()) / 100.0)
                            tech = int((lab_unit + oh) * float(self.tech_fee_rate_var.get()) / 100.0)
                            unit_cost = mat_unit + lab_unit + oh + tech
                            
                            self.contract_vars[key]["c_price"] = unit_cost
                        except Exception:
                            unit_cost = self.contract_vars[key].get("c_price", 0)
                            
                        amt = float(val) * unit_cost
                        self.contract_vars[key]["contract"].set(f"{int(amt):,}")
                    
        msg = f"총 {updated_count}개의 항목이 업데이트 되었습니다.\n\n[업데이트 샘플]\n" + "\n".join(debug_msg)
        self.export_billing_data()
        messagebox.showinfo("불러오기 완료", msg)

    def load_project(self):
        previous_state = self._capture_billing_state()
        previous_records = deepcopy(self.records)
        applied = False
        try:
            filepaths = filedialog.askopenfilenames(filetypes=[("NDT Project", "*.ndt")], title="작업 불러오기 (여러 파일 선택 시 병합됨)")
            if not filepaths: return
            
            prepared_records = []
            
            # 다중 파일 선택 시 순서 보장을 위해 정렬
            filepaths = sorted(filepaths)
            
            latest_data = None
            max_round = -1
            
            for filepath in filepaths:
                with open(filepath, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                    
                current_records = data.get("records", [])
                if not isinstance(current_records, list) or not all(isinstance(row, dict) for row in current_records):
                    raise ValueError('작업 기록 형식이 올바르지 않습니다.')
                for record in current_records:
                    for key in ('date', 'loc', 'ndt_type', 'work_time', 'material_type', 'qty', 'unit', 'subtotal'):
                        if key not in record:
                            raise ValueError(f'작업 기록의 필수 항목이 없습니다: {key}')
                    for key in ('qty', 'subtotal', 'unit_price', 'mat_cost', 'lab_cost', 'overhead', 'tech', 'vat', 'total_amount'):
                        if key in record:
                            value = float(str(record[key]).replace(',', '') or 0)
                            if not __import__('math').isfinite(value):
                                raise ValueError(f'유효하지 않은 금액/수량: {key}')
                            record[key] = value
                prepared_records.extend(current_records)
                
                curr_round = data.get("round", 1)
                if curr_round > max_round:
                    max_round = curr_round
                    latest_data = data
            
            if not latest_data: return
            
            applied = True
            self.records = prepared_records
            self.round_var.set(latest_data.get("round", max_round))
            for backup_round, items in latest_data.get("claims", {}).items():
                if backup_round in self.claims and self.claims[backup_round] != items:
                    raise ValueError(f"제{backup_round}회 청구 이력이 기존 자료와 다릅니다.")
                self.claims[backup_round] = deepcopy(items)
            self.forecast_start.set(latest_data.get("forecast_start", ""))
            cont = latest_data.get("contract", {})
            
            # 하위 호환성 (과거 저장 파일에 'RT' 하나만 있는 경우 RT_B에 모두 몰아넣음)
            if "RT" in cont and "RT_B" not in cont:
                cont["RT_B"] = cont.pop("RT")
                
            for t, v in self.contract_vars.items():
                if t in cont:
                    cq = cont[t].get("c_qty", 0.0)
                    pq = cont[t].get("p_qty", 0.0)
                    v["c_qty"].set(f"{int(cq):,}" if cq.is_integer() else f"{cq:,.2f}")
                    v["contract"].set(f"{cont[t].get('contract', 0):,}")
                    v["p_qty"].set(f"{int(pq):,}" if pq.is_integer() else f"{pq:,.2f}")
                    v["prev"].set(f"{cont[t].get('prev', 0):,}")
            
            self.update_qty_summary()
            
            ex = latest_data.get("expenses", {})
            self.exp_vars["equip"]["budget"].set(f"{ex.get('equip_budget', 41000000):,}")
            self.exp_vars["equip"]["prev"].set(f"{ex.get('equip_prev', 0):,}")
            self.exp_vars["equip"]["curr"].set(ex.get("equip", 0))
            
            self.exp_vars["safety"]["budget"].set(f"{ex.get('safety_budget', 28507303):,}")
            self.exp_vars["safety"]["prev"].set(f"{ex.get('safety_prev', 0):,}")
            self.exp_vars["safety"]["curr"].set(ex.get("safety", 0))
            
            self.exp_vars["travel"]["budget"].set(f"{ex.get('travel_budget', 2226096):,}")
            self.exp_vars["travel"]["prev"].set(f"{ex.get('travel_prev', 0):,}")
            self.exp_vars["travel"]["curr"].set(ex.get("travel", 0))
            
            self.exp_vars["print"]["budget"].set(f"{ex.get('print_budget', 481600):,}")
            self.exp_vars["print"]["prev"].set(f"{ex.get('print_prev', 0):,}")
            self.exp_vars["print"]["curr"].set(ex.get("print", 0))
            
            self.exp_vars["liability"]["budget"].set(f"{ex.get('liability_budget', 14729000):,}")
            self.exp_vars["liability"]["prev"].set(f"{ex.get('liability_prev', 0):,}")
            self.exp_vars["liability"]["curr"].set(ex.get("liability", 0))
            
            tot = latest_data.get("total_amt", {})
            self.total_contract_var.set(f"{tot.get('contract', 288268000):,}")
            self.total_prev_var.set(f"{tot.get('prev', 0):,}")
            
            if not self.save_billing_records():
                self.records = previous_records
                self._restore_billing_state(previous_state)
                self.update_qty_summary()
                return
            self.load_billing_records()
            msg = f"총 {len(filepaths)}개의 작업 파일에서 {len(self.records)}개의 기록을 성공적으로 병합하여 불러왔습니다."
            messagebox.showinfo("불러오기 완료", msg)
        except Exception as e:
            if applied:
                self.records = previous_records
                self._restore_billing_state(previous_state)
                self.update_qty_summary()
            messagebox.showerror("오류", f"불러오기 중 오류가 발생했습니다: {e}")

    def open_section_line_billing_dialog(self):
        try:
            dlg = SectionLineBillingDialog(self, history=None, config=CONFIG)
        except Exception as e:
            messagebox.showerror("오류", f"구간/라인별 기성청구 창을 여는 중 오류가 발생했습니다:\n{e}")

    def open_report_hub(self):
        import subprocess
        import sys
        import os
        hub_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "문서_통합_관리_허브.py")
        if os.path.exists(hub_path):
            subprocess.Popen([sys.executable, hub_path])
        else:
            messagebox.showerror("오류", "문서_통합_관리_허브.py 파일을 찾을 수 없습니다.")

    def open_settings(self):
        top = tk.Toplevel(self)
        top.title("단가 설정 (Settings)")
        top.geometry("450x550")
        top.configure(padx=20, pady=20)
        
        ttk.Label(top, text="[재료비 단가 설정]", font=("Arial", 11, "bold")).pack(anchor=tk.W, pady=(0, 5))
        mat_vars = {}
        for k, v in MATERIAL_COST.items():
            f = ttk.Frame(top)
            f.pack(fill=tk.X, pady=2)
            ttk.Label(f, text=k, width=25).pack(side=tk.LEFT)
            var = tk.IntVar(value=v)
            ttk.Entry(f, textvariable=var, width=15).pack(side=tk.RIGHT)
            mat_vars[k] = var
            
        ttk.Label(top, text="[인건비 단가 설정]", font=("Arial", 11, "bold")).pack(anchor=tk.W, pady=(20, 5))
        lab_vars = {}
        for w_time in ["일반", "야간", "휴일"]:
            ttk.Label(top, text=f"■ {w_time}", font=("Arial", 9, "bold")).pack(anchor=tk.W, pady=(5, 2))
            lab_vars[w_time] = {}
            for t in ["RT", "UT", "PT"]:
                f = ttk.Frame(top)
                f.pack(fill=tk.X, pady=2)
                ttk.Label(f, text=f"{w_time} - {t}", width=25).pack(side=tk.LEFT)
                var = tk.IntVar(value=LABOR_COST[w_time][t])
                ttk.Entry(f, textvariable=var, width=15).pack(side=tk.RIGHT)
                lab_vars[w_time][t] = var
                
        def save_and_close():
            global MATERIAL_COST, LABOR_COST
            for k, var in mat_vars.items():
                MATERIAL_COST[k] = var.get()
            for w_time in lab_vars:
                for t, var in lab_vars[w_time].items():
                    LABOR_COST[w_time][t] = var.get()
            CONFIG["MATERIAL_COST"] = MATERIAL_COST
            CONFIG["LABOR_COST"] = LABOR_COST
            try:
                save_config({"MATERIAL_COST": MATERIAL_COST, "LABOR_COST": LABOR_COST})
            except (OSError, RuntimeError, ValueError) as exc:
                messagebox.showerror("단가 저장 실패", str(exc), parent=top)
                return
            messagebox.showinfo("저장 완료", "새로운 단가가 저장되었습니다.")
            top.destroy()
            
        ttk.Button(top, text="단가 저장하기", command=save_and_close).pack(pady=20, ipady=5, fill=tk.X)

    def export_to_excel(self):
        from site_apps.central.src.services.ndt_billing_excel_exporter import (
            export_to_excel as _export_to_excel,
        )
        return _export_to_excel(self)

    def show_contract_status(self):
        win = tk.Toplevel(self)
        win.title("가산~가평 총 계약 수량")
        win.geometry("500x350")
        
        main_frame = ttk.Frame(win, padding=20)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        ttk.Label(main_frame, text="📄 프로젝트 총 계약 수량 (실검사 물량 기준)", font=("Arial", 13, "bold")).pack(pady=(0, 15))
        
        tree = ttk.Treeview(main_frame, columns=("Type", "Pipeline", "Plant", "Total"), show="headings", height=8)
        tree.heading("Type", text="검사 종류")
        tree.heading("Pipeline", text="수송배관 (열배관)")
        tree.heading("Plant", text="플랜트 (관리소)")
        tree.heading("Total", text="총계")
        
        tree.column("Type", width=120, anchor=tk.CENTER)
        tree.column("Pipeline", width=100, anchor=tk.E)
        tree.column("Plant", width=100, anchor=tk.E)
        tree.column("Total", width=100, anchor=tk.E)
        
        pipe = CONTRACT_QTY.get("열배관", {})
        plant = CONTRACT_QTY.get("플랜트(관리소)", {})
        
        items = [
            ("RT (B필름: 17\")", pipe.get("RT_B", 0), plant.get("RT_B", 0), "매"),
            ("RT (A필름: 12\")", pipe.get("RT_A", 0), plant.get("RT_A", 0), "매"),
            ("RT (A/2필름: 6\")", pipe.get("RT_A2", 0), plant.get("RT_A2", 0), "매"),
            ("UT", pipe.get("UT", 0), plant.get("UT", 0), "M"),
            ("PT", pipe.get("PT", 0), plant.get("PT", 0), "M")
        ]
        
        for name, p_val, pl_val, unit in items:
            total = round(p_val + pl_val, 2)
            tree.insert("", tk.END, values=(
                name,
                f"{p_val:,.2f}".rstrip('0').rstrip('.') + f" {unit}",
                f"{pl_val:,.2f}".rstrip('0').rstrip('.') + f" {unit}",
                f"{total:,.2f}".rstrip('0').rstrip('.') + f" {unit}"
            ))
            
        tree.pack(fill=tk.BOTH, expand=True)
        ttk.Button(main_frame, text="닫기", command=win.destroy).pack(pady=15)

    def open_settings(self):
        settings_win = tk.Toplevel(self)
        settings_win.title("단가 설정")
        settings_win.geometry("450x650")
        
        main_frame = ttk.Frame(settings_win)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        canvas = tk.Canvas(main_frame)
        scrollbar = ttk.Scrollbar(main_frame, orient="vertical", command=canvas.yview)
        scrollable_frame = ttk.Frame(canvas)

        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(
                scrollregion=canvas.bbox("all")
            )
        )

        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side="left", fill="both", expand=True, padx=10, pady=10)
        scrollbar.pack(side="right", fill="y")
        
        self.setting_entries = {}
        
        row = 0
        ttk.Label(scrollable_frame, text="[ 재료비 단가 (원) ]", font=("Arial", 12, "bold")).grid(row=row, column=0, columnspan=2, pady=10, sticky="w")
        row += 1
        for key, val in MATERIAL_COST.items():
            ttk.Label(scrollable_frame, text=key).grid(row=row, column=0, padx=10, pady=2, sticky="w")
            var = tk.StringVar(value=str(val))
            ttk.Entry(scrollable_frame, textvariable=var, width=15).grid(row=row, column=1, padx=10, pady=2)
            self.setting_entries[("MATERIAL_COST", key)] = var
            row += 1
            
        ttk.Label(scrollable_frame, text="[ 인건비 단가 (원) ]", font=("Arial", 12, "bold")).grid(row=row, column=0, columnspan=2, pady=(20, 10), sticky="w")
        row += 1
        for loc_type, times in LABOR_COST.items():
            ttk.Label(scrollable_frame, text=f"- {loc_type}", font=("Arial", 10, "bold")).grid(row=row, column=0, columnspan=2, pady=5, sticky="w")
            row += 1
            for work_time, ndts in times.items():
                for ndt_type, val in ndts.items():
                    ttk.Label(scrollable_frame, text=f"{work_time}검사 - {ndt_type}").grid(row=row, column=0, padx=30, pady=2, sticky="w")
                    var = tk.StringVar(value=str(val))
                    ttk.Entry(scrollable_frame, textvariable=var, width=15).grid(row=row, column=1, padx=10, pady=2)
                    self.setting_entries[("LABOR_COST", loc_type, work_time, ndt_type)] = var
                    row += 1
                    
        def save_and_close():
            try:
                for key_tuple, var in self.setting_entries.items():
                    if key_tuple[0] == "MATERIAL_COST":
                        MATERIAL_COST[key_tuple[1]] = int(var.get().replace(",", ""))
                    elif key_tuple[0] == "LABOR_COST":
                        LABOR_COST[key_tuple[1]][key_tuple[2]][key_tuple[3]] = int(var.get().replace(",", ""))
                
                save_config({"MATERIAL_COST": MATERIAL_COST, "LABOR_COST": LABOR_COST})
                messagebox.showinfo("저장 완료", "단가 설정이 파일(config.json)에 정상적으로 저장되었습니다.\n변경된 단가는 다음 계산부터 바로 적용됩니다.", parent=settings_win)
                settings_win.destroy()
            except ValueError:
                messagebox.showerror("오류", "모든 단가는 숫자 형식이어야 합니다.", parent=settings_win)
            except (OSError, RuntimeError) as exc:
                messagebox.showerror("단가 저장 실패", str(exc), parent=settings_win)
                
        ttk.Button(settings_win, text="저장 및 닫기", command=save_and_close).pack(pady=10)

if __name__ == '__main__':
    root = tk.Tk()
    app = NDTCalculatorTab(root)
    app.pack(fill=tk.BOTH, expand=True)
    root.mainloop()
