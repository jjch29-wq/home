"""Standalone OmniPC PAUT batch-capture application."""

import os
import time
import subprocess
import threading
import ctypes
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except:
        pass
import pyautogui
pyautogui.FAILSAFE = False
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
from pathlib import Path
import json
import re


PROFILE_LABELS = {
    "opd_single": "OPD Single (파일명 끝 90/270)",
    "opd_dual": "OPD Dual",
    "nde": "NDE",
}


def classify_capture_profile(path):
    """Return the capture profile key for an OmniPC data file."""
    path = Path(path)
    if path.suffix.lower() == ".nde":
        return "nde"
    if re.search(r"(?:^|\D)(?:90|270)$", path.stem):
        return "opd_single"
    return "opd_dual"


def click_steps_for_profile(profile_key):
    """Return the configured click steps that apply to a capture layout."""
    if profile_key == "opd_single":
        return (2, 3)
    if profile_key == "opd_dual":
        return (1, 2, 3)
    return ()

def wait_for_omnipc():
    import pygetwindow as gw
    deadline = time.monotonic() + 30
    while time.monotonic() < deadline:
        window = gw.getActiveWindow()
        if window and 'omnipc' in window.title.casefold() and window.isMaximized:
            return
        time.sleep(1)
    raise TimeoutError("OmniPC 최대화 화면 대기 시간 초과")


def dual_screen_ready(image):
    """Check the two sector views and the left edge of the lower scan."""
    sample = image.convert("RGB").resize((100, 50))

    def bright_count(box):
        left, top, right, bottom = box
        return sum(min(sample.getpixel((x, y))) > 180
                   for y in range(top, bottom) for x in range(left, right))

    return (100 <= bright_count((23, 2, 58, 22)) <= 600
            and 100 <= bright_count((63, 2, 98, 22)) <= 600
            and bright_count((23, 30, 41, 47)) >= 40)


class SnippingToolOverlay:
    def __init__(self, parent, callback):
        self.parent = parent
        self.callback = callback
        self.top = tk.Toplevel(parent)
        self.top.attributes('-alpha', 0.4)
        self.top.attributes('-fullscreen', True)
        self.top.attributes('-topmost', True)
        self.top.configure(background='black')
        self.top.config(cursor="cross")
        
        self.canvas = tk.Canvas(self.top, cursor="cross", bg="black")
        self.canvas.pack(fill="both", expand=True)
        
        self.start_x = None
        self.start_y = None
        self.rect = None
        
        self.canvas.bind("<ButtonPress-1>", self.on_button_press)
        self.canvas.bind("<B1-Motion>", self.on_move_press)
        self.canvas.bind("<ButtonRelease-1>", self.on_button_release)
        self.top.bind("<Escape>", lambda e: self.top.destroy())
        
    def on_button_press(self, event):
        self.start_x = event.x
        self.start_y = event.y
        self.rect = self.canvas.create_rectangle(self.start_x, self.start_y, 1, 1, outline='red', width=3, fill="white")
        
    def on_move_press(self, event):
        curX, curY = (event.x, event.y)
        self.canvas.coords(self.rect, self.start_x, self.start_y, curX, curY)
        
    def on_button_release(self, event):
        end_x, end_y = (event.x, event.y)
        x1 = min(self.start_x, end_x)
        y1 = min(self.start_y, end_y)
        w = abs(end_x - self.start_x)
        h = abs(end_y - self.start_y)
        
        # 실제 화면의 절대 좌표 구하기 (다중 모니터 대응)
        root_x = self.top.winfo_rootx()
        root_y = self.top.winfo_rooty()
        abs_x1 = root_x + x1
        abs_y1 = root_y + y1
        
        self.top.destroy()
        if w > 10 and h > 10:
            self.callback([abs_x1, abs_y1, w, h])

class AutoCaptureApp:
    def __init__(self, root):
        self.root = root
        self.root.title("OmniPC Auto Capture")
        self.root.geometry("550x850")
        
        # 설정 파일 경로 (현재 폴더)
        self.config_file = Path(__file__).parent / "auto_capture_config.json"
        
        # 기본 설정값
        self.config = {
            "data_dir": r"C:\Users\jjch2\Desktop\data",
            "capture_dir": r"C:\Users\jjch2\Desktop\captuer",
            "shortcut": r"C:\Users\jjch2\Desktop\OmniPC 6.0.lnk",
            "delay": 12,
            "use_click": True,
            "click1_x": 0, "click1_y": 0,
            "click2_x": 0, "click2_y": 0,
            "click3_x": 0, "click3_y": 0,
            "use_region": False,
            "region": [0, 0, 0, 0] # x, y, w, h
        }
        self.load_config()
        self.ensure_capture_profiles()
        self.resolve_omnipc_path()
        self.create_widgets()
        
        # Ensure config is saved when window is closed
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
        
    def on_closing(self):
        self.save_config()
        self.root.destroy()
        
    def load_config(self):
        if self.config_file.exists():
            try:
                with open(self.config_file, "r", encoding="utf-8") as f:
                    loaded = json.load(f)
                    self.config.update(loaded)
            except:
                pass

    def ensure_capture_profiles(self):
        """Migrate the old shared settings to per-file-type profiles."""
        legacy = {
            "use_click": self.config.get("use_click", True),
            "click1_x": self.config.get("click1_x", 0),
            "click1_y": self.config.get("click1_y", 0),
            "click2_x": self.config.get("click2_x", 0),
            "click2_y": self.config.get("click2_y", 0),
            "click3_x": self.config.get("click3_x", 0),
            "click3_y": self.config.get("click3_y", 0),
            "use_region": self.config.get("use_region", False),
            "region": self.config.get("region", [0, 0, 0, 0]),
        }
        profiles = self.config.setdefault("capture_profiles", {})
        for key in PROFILE_LABELS:
            profiles.setdefault(key, dict(legacy))
        self.active_profile_key = self.config.get("active_profile", "opd_dual")
        if self.active_profile_key not in PROFILE_LABELS:
            self.active_profile_key = "opd_dual"

    def current_profile(self):
        return self.config["capture_profiles"][self.active_profile_key]

    def resolve_omnipc_path(self):
        """Replace a stale machine-specific OmniPC path with a local install."""
        configured = Path(self.config.get("shortcut", ""))
        if configured.is_file():
            return

        candidates = [
            Path.home() / "Desktop" / "OmniPC 6.0.lnk",
            Path(os.environ.get("APPDATA", ""))
            / "Microsoft/Windows/Start Menu/Programs/Evident/OmniPC 6.0/OmniPC 6.0.lnk",
            Path(os.environ.get("ProgramFiles", r"C:\Program Files"))
            / "Evident/OmniPC 6/6.0/OmniPC.exe",
            Path(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"))
            / "Evident/OmniPC 6/6.0/OmniPC.exe",
        ]
        for candidate in candidates:
            if candidate.is_file():
                self.config["shortcut"] = str(candidate)
                return
                
    def save_config(self):
        # 현재 UI의 값들을 config에 업데이트 후 저장
        self.config["data_dir"] = self.data_var.get()
        self.config["capture_dir"] = self.capture_var.get()
        self.config["shortcut"] = self.shortcut_var.get()
        self.config["delay"] = self.delay_var.get()
        self.save_profile_fields()
        self.config["active_profile"] = self.active_profile_key
        try:
            with open(self.config_file, "w", encoding="utf-8") as f:
                json.dump(self.config, f, indent=4)
        except Exception as e:
            print("설정 저장 실패:", e)

    def save_profile_fields(self):
        if not hasattr(self, "use_click_var"):
            return
        profile = self.current_profile()
        profile["use_click"] = self.use_click_var.get()
        profile["click1_x"] = self.c1_x.get()
        profile["click1_y"] = self.c1_y.get()
        profile["click2_x"] = self.c2_x.get()
        profile["click2_y"] = self.c2_y.get()
        profile["click3_x"] = self.c3_x.get()
        profile["click3_y"] = self.c3_y.get()
        profile["use_region"] = self.use_region_var.get()

    def change_profile(self, *_):
        self.save_profile_fields()
        selected_label = self.profile_var.get()
        self.active_profile_key = next(
            key for key, label in PROFILE_LABELS.items() if label == selected_label
        )
        profile = self.current_profile()
        self.use_region_var.set(profile.get("use_region", False))
        self.use_click_var.set(profile.get("use_click", True))
        for var, field in (
            (self.c1_x, "click1_x"), (self.c1_y, "click1_y"),
            (self.c2_x, "click2_x"), (self.c2_y, "click2_y"),
            (self.c3_x, "click3_x"), (self.c3_y, "click3_y"),
        ):
            var.set(profile.get(field, 0))
        self.region_label.config(text=self.format_region_text())
        self.update_profile_controls()
        self.save_config()

    def update_profile_controls(self):
        """Disable controls that are not used by the selected layout."""
        state = "disabled" if self.active_profile_key == "opd_single" else "normal"
        self.c1_x_entry.config(state=state)
        self.c1_y_entry.config(state=state)
        self.c1_pos_button.config(state=state)

    def create_widgets(self):
        # --- Data Directory ---
        tk.Label(self.root, text="데이터 폴더 (.opd 파일 위치):").pack(anchor="w", padx=10, pady=(10, 0))
        frame1 = tk.Frame(self.root)
        frame1.pack(fill="x", padx=10)
        self.data_var = tk.StringVar(value=self.config["data_dir"])
        tk.Entry(frame1, textvariable=self.data_var).pack(side="left", fill="x", expand=True, padx=(0, 5))
        tk.Button(frame1, text="찾아보기", command=lambda: self.browse_dir(self.data_var)).pack(side="right")
        
        # --- Capture Directory ---
        tk.Label(self.root, text="캡처 저장 폴더:").pack(anchor="w", padx=10, pady=(10, 0))
        frame2 = tk.Frame(self.root)
        frame2.pack(fill="x", padx=10)
        self.capture_var = tk.StringVar(value=self.config["capture_dir"])
        tk.Entry(frame2, textvariable=self.capture_var).pack(side="left", fill="x", expand=True, padx=(0, 5))
        tk.Button(frame2, text="찾아보기", command=lambda: self.browse_dir(self.capture_var)).pack(side="right")
        
        # --- Shortcut Path ---
        tk.Label(self.root, text="OmniPC 바로가기 경로:").pack(anchor="w", padx=10, pady=(10, 0))
        frame3 = tk.Frame(self.root)
        frame3.pack(fill="x", padx=10)
        self.shortcut_var = tk.StringVar(value=self.config["shortcut"])
        tk.Entry(frame3, textvariable=self.shortcut_var).pack(side="left", fill="x", expand=True, padx=(0, 5))
        tk.Button(frame3, text="찾아보기", command=lambda: self.browse_file(self.shortcut_var)).pack(side="right")
        
        # --- Delay Time ---
        frame4 = tk.Frame(self.root)
        frame4.pack(fill="x", padx=10, pady=10)
        tk.Label(frame4, text="대기 시간(초): ").pack(side="left")
        self.delay_var = tk.IntVar(value=self.config["delay"])
        tk.Entry(frame4, textvariable=self.delay_var, width=5).pack(side="left")
        tk.Label(frame4, text=" (파일 열고 캡처할 때까지 대기)").pack(side="left")
        
        pf = tk.Frame(self.root)
        pf.pack(fill="x", padx=10, pady=(0, 5))
        tk.Label(pf, text="화면 설정 유형: ").pack(side="left")
        self.profile_var = tk.StringVar(value=PROFILE_LABELS[self.active_profile_key])
        tk.OptionMenu(
            pf, self.profile_var, *PROFILE_LABELS.values(), command=self.change_profile
        ).pack(side="left", fill="x", expand=True)
        tk.Label(pf, text="파일명으로 자동 적용").pack(side="left", padx=5)

        # --- Capture Region Settings Frame ---
        rf = tk.LabelFrame(self.root, text="캡처 영역 설정")
        rf.pack(fill="x", padx=10, pady=5)
        
        profile = self.current_profile()
        self.use_region_var = tk.BooleanVar(value=profile.get("use_region", False))
        tk.Checkbutton(rf, text="전체 화면 대신 지정된 영역만 캡처", variable=self.use_region_var).grid(row=0, column=0, columnspan=2, sticky="w", padx=5)
        
        tk.Button(rf, text="영역 드래그로 선택하기", command=self.start_region_select, bg="#ffdddd").grid(row=1, column=0, padx=10, pady=5)
        self.region_label = tk.Label(rf, text=self.format_region_text())
        self.region_label.grid(row=1, column=1, sticky="w")
        
        # --- Click Settings Frame ---
        lf = tk.LabelFrame(self.root, text="자동 클릭 위치 설정 (캡처 전 메뉴 조작)")
        lf.pack(fill="x", padx=10, pady=5)
        
        self.use_click_var = tk.BooleanVar(value=profile.get("use_click", True))
        tk.Checkbutton(lf, text="캡처 전 자동 클릭 기능 사용", variable=self.use_click_var).grid(row=0, column=0, columnspan=4, sticky="w", padx=5)
        
        # Click 1
        tk.Label(lf, text="1. Single/Multiple 토글 (Dual 전용):").grid(row=1, column=0, sticky="e", padx=5)
        self.c1_x = tk.IntVar(value=profile.get("click1_x", 0))
        self.c1_y = tk.IntVar(value=profile.get("click1_y", 0))
        self.c1_x_entry = tk.Entry(lf, textvariable=self.c1_x, width=5)
        self.c1_x_entry.grid(row=1, column=1)
        self.c1_y_entry = tk.Entry(lf, textvariable=self.c1_y, width=5)
        self.c1_y_entry.grid(row=1, column=2)
        self.c1_pos_button = tk.Button(
            lf, text="위치 지정(7초)", command=lambda: self.get_pos(self.c1_x, self.c1_y)
        )
        self.c1_pos_button.grid(row=1, column=3, padx=5, pady=2)
        
        # Click 2
        tk.Label(lf, text="2. Layouts 메뉴 클릭:").grid(row=2, column=0, sticky="e", padx=5)
        self.c2_x = tk.IntVar(value=profile.get("click2_x", 0))
        self.c2_y = tk.IntVar(value=profile.get("click2_y", 0))
        tk.Entry(lf, textvariable=self.c2_x, width=5).grid(row=2, column=1)
        tk.Entry(lf, textvariable=self.c2_y, width=5).grid(row=2, column=2)
        tk.Button(lf, text="위치 지정(7초)", command=lambda: self.get_pos(self.c2_x, self.c2_y)).grid(row=2, column=3, padx=5, pady=2)
        
        # Click 3
        tk.Label(lf, text="3. A-C-S (PA) 항목 클릭:").grid(row=3, column=0, sticky="e", padx=5)
        self.c3_x = tk.IntVar(value=profile.get("click3_x", 0))
        self.c3_y = tk.IntVar(value=profile.get("click3_y", 0))
        tk.Entry(lf, textvariable=self.c3_x, width=5).grid(row=3, column=1)
        tk.Entry(lf, textvariable=self.c3_y, width=5).grid(row=3, column=2)
        tk.Button(lf, text="위치 지정(7초)", command=lambda: self.get_pos(self.c3_x, self.c3_y)).grid(row=3, column=3, padx=5, pady=2)
        self.update_profile_controls()
        
        # --- Start Button ---
        self.start_btn = tk.Button(self.root, text="▶ 자동 캡처 시작", bg="lightblue", font=("Arial", 11, "bold"), command=self.start_capture_thread)
        self.start_btn.pack(pady=10, fill="x", padx=50)
        
        # --- Log Text ---
        tk.Label(self.root, text="진행 상황:").pack(anchor="w", padx=10)
        self.log_text = scrolledtext.ScrolledText(self.root, height=10)
        self.log_text.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        
    def format_region_text(self):
        r = self.current_profile().get("region", [0,0,0,0])
        if r == [0,0,0,0]:
            return "지정되지 않음 (전체 화면)"
        return f"현재 영역: {r[2]}x{r[3]} (시작: {r[0]},{r[1]})"
        
    def start_region_select(self):
        messagebox.showinfo("영역 지정", "확인을 누르시면 화면 전체가 까맣게 변합니다.\n마우스로 화면에서 캡처할 영역을 주욱 드래그해 주세요!\n(취소하려면 키보드의 Esc 키를 누르세요)")
        SnippingToolOverlay(self.root, self.on_region_selected)
        
    def on_region_selected(self, rect):
        self.current_profile()["region"] = rect
        self.use_region_var.set(True)
        self.region_label.config(text=self.format_region_text())
        self.save_config()
        self.log(f"✅ 캡처 영역이 지정되었습니다! {self.format_region_text()}")

    def browse_dir(self, var):
        folder = filedialog.askdirectory(initialdir=var.get())
        if folder:
            var.set(folder)
            self.save_config()
            
    def browse_file(self, var):
        file = filedialog.askopenfilename(initialdir=os.path.dirname(var.get()), filetypes=[("Shortcut", "*.lnk"), ("Executable", "*.exe"), ("All files", "*.*")])
        if file:
            var.set(file)
            self.save_config()
            
    def log(self, msg):
        self.log_text.insert(tk.END, msg + "\n")
        self.log_text.see(tk.END)
        self.root.update()

    def get_pos(self, var_x, var_y):
        self.start_btn.config(state="disabled")
        self.log("\n[위치 저장] 7초 뒤 현재 마우스 위치가 저장됩니다.")
        self.log("여유있게 마우스를 원하는 버튼 위로 옮겨두세요!")
        for i in range(7, 0, -1):
            self.log(f"{i}초 전...")
            self.root.update()
            time.sleep(1)
        x, y = pyautogui.position()
        var_x.set(x)
        var_y.set(y)
        self.log(f"✅ 위치 저장 완료: X={x}, Y={y}\n")
        self.start_btn.config(state="normal")
        self.save_config()

    def start_capture_thread(self):
        self.save_config()
        self.start_btn.config(state="disabled", text="진행 중...")
        self.log_text.delete(1.0, tk.END)
        threading.Thread(target=self.run_capture, daemon=True).start()

    def set_capture_window_hidden(self, hidden):
        """Hide or restore the app on Tk's UI thread and wait for completion."""
        completed = threading.Event()

        def apply_visibility():
            try:
                if hidden:
                    # withdraw() removes the window from the desktop completely;
                    # iconify() can remain visible during the Windows animation.
                    self.root.withdraw()
                else:
                    self.root.deiconify()
                    self.root.lift()
                self.root.update_idletasks()
            finally:
                completed.set()

        self.root.after(0, apply_visibility)
        completed.wait(timeout=3)
        if hidden:
            # Give the desktop compositor time to remove the last window frame.
            time.sleep(0.3)

    def run_capture(self):
        try:
            data_dir = Path(self.data_var.get())
            capture_dir = Path(self.capture_var.get())
            shortcut_path = self.shortcut_var.get()
            delay = self.delay_var.get()
            
            if not data_dir.exists():
                self.log(f"에러: 데이터 폴더를 찾을 수 없습니다. ({data_dir})")
                return

            if not Path(shortcut_path).is_file():
                self.log(f"에러: OmniPC 실행 경로를 찾을 수 없습니다. ({shortcut_path})")
                messagebox.showerror(
                    "OmniPC 경로 오류",
                    "OmniPC 바로가기 또는 실행 파일을 다시 선택해주세요.",
                )
                return
                
            capture_dir.mkdir(parents=True, exist_ok=True)
            opd_files = list(data_dir.glob("*.opd"))
            nde_files = list(data_dir.glob("*.nde"))
            all_files = opd_files + nde_files
            self.log(f"총 {len(all_files)}개의 데이터 파일(.opd {len(opd_files)}개, .nde {len(nde_files)}개)을 찾았습니다.\n")
            
            if len(all_files) == 0:
                self.log("작업을 취소합니다. 폴더 내에 처리할 데이터 파일이 없습니다.")
                return

            pending = [(path, False) for path in all_files]
            failed = []
            for idx, (target_file, retry) in enumerate(pending, 1):
                profile_key = classify_capture_profile(target_file)
                profile = self.config["capture_profiles"][profile_key]
                self.log(f"  -> 자동 분류: {PROFILE_LABELS[profile_key]}")
                progress = '재시도' if retry else f'{idx}/{len(all_files)}'
                self.log(f"[{progress}] {target_file.name} 처리 중...")
                
                try:
                    # 캡처 앱이 결과 이미지에 포함되지 않도록 완전히 숨긴다.
                    self.set_capture_window_hidden(True)

                    # 1. 프로그램 실행 (경로에 공백이 있어도 안전하게 실행되도록 start 명령어 사용)
                    os.system(f'start "" "{shortcut_path}" "{target_file}"')
                    
                    # 2. 대기 (카운트다운 로그 표시 - 창은 내려가 있음)
                    for i in range(delay, 0, -1):
                        self.log(f"  -> 화면 로딩 대기 중... {i}초 남음")
                        time.sleep(1)

                    # 3. 자동 클릭 수행 (체크된 경우이고 .opd 파일일 때만)
                    if profile.get("use_click", False):
                        if target_file.suffix.lower() == '.opd':
                            self.log("  -> 창을 최대화하고 설정된 메뉴 위치를 클릭합니다 (.opd 파일)")
                            
                            # 창 최대화 보장
                            try:
                                import pygetwindow as gw
                                windows = gw.getWindowsWithTitle('OmniPC')
                                for w in windows:
                                    if w.title == 'OmniPC' or 'OmniPC' in w.title:
                                        if not w.isMaximized:
                                            w.maximize()
                                        w.activate()
                                time.sleep(1.0)
                            except Exception as e:
                                self.log(f"  -> 창 상태 변경 실패 (무시됨): {e}")

                            # 클릭 과정이 눈에 보이도록 마우스를 부드럽게 이동
                            for click_number in click_steps_for_profile(profile_key):
                                if profile_key == 'opd_dual':
                                    wait_for_omnipc()
                                x = profile.get(f"click{click_number}_x", 0)
                                y = profile.get(f"click{click_number}_y", 0)
                                if x or y:
                                    pyautogui.moveTo(x, y, duration=0.5)
                                    pyautogui.click()
                                    time.sleep(1.0)
                        else:
                            self.log("  -> .nde 파일이므로 자동 클릭 과정을 생략합니다.")
                        
                    # 4. 캡처
                    screenshot_path = capture_dir / f"{target_file.stem}_capture.png"
                    
                    reg = profile.get("region") if profile.get("use_region") else None
                    region = tuple(reg) if reg and any(reg) else None
                    frame = pyautogui.screenshot(region=region)
                    if profile_key == "opd_dual":
                        deadline = time.monotonic() + 30
                        while not dual_screen_ready(frame):
                            if time.monotonic() >= deadline:
                                raise TimeoutError("듀얼 검사 화면 미완성 · 저장 생략")
                            time.sleep(1)
                            frame = pyautogui.screenshot(region=region)
                    frame.save(screenshot_path)
                    self.log(f"  -> 캡처 완료: {screenshot_path.name}")
                    
                except Exception as e:
                    self.log(f"  -> ❌ 에러 발생: {e}")
                    if isinstance(e, TimeoutError) and not retry:
                        pending.append((target_file, True))
                        self.log("  -> 목록 마지막에 한 번 더 실행합니다.")
                    else:
                        failed.append(target_file.name)
                    
                finally:
                    # 캡처 완료(또는 에러) 후 창 다시 복원
                    self.set_capture_window_hidden(False)
                    
                    # 5. 프로그램 강제 종료
                    subprocess.run(['taskkill', '/F', '/IM', 'OmniPC.exe'], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                    self.log("  -> 다음 파일을 위해 프로그램을 닫습니다.\n")
                    time.sleep(2)
                    
            result = f"성공 {len(all_files)-len(failed)}건 · 실패 {len(failed)}건"
            self.log(result)
            if failed:
                self.log("\n".join(failed))
                messagebox.showwarning("캡처 실패", result + "\n" + "\n".join(failed[:10]))
            else:
                messagebox.showinfo("완료", result)
            
        except Exception as e:
            self.log(f"치명적 에러 발생: {e}")
        finally:
            self.start_btn.config(state="normal", text="▶ 자동 캡처 시작")

if __name__ == "__main__":
    root = tk.Tk()
    app = AutoCaptureApp(root)
    root.mainloop()
