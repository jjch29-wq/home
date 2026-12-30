"""한국지역난방 중앙지사 실행기 - 모바일/클라우드 자동 동기화 지원."""
from pathlib import Path
import os
import sys
import threading
from time import perf_counter

sys.path.insert(0, str(Path(__file__).resolve().parents[2]))
from site_apps.central.src.app import MaterialManager
from site_apps.central.src.runtime_profile import is_development

class CentralMaterialManager(MaterialManager):
    def __init__(self, root):
        super().__init__(root)
        if is_development():
            self.root.title('[개발용 · 운영 동기화 차단] 중앙지사 자재관리')
            return
        self.root.title("한국지역난방공사 중앙지사 - 자재 및 소모품 관리 시스템")
        self.root.after_idle(self._start_periodic_sync, True)

    def _restore_last_sync_status(self, last_success):
        if not last_success:
            return
        self._last_sync_success_at = last_success
        if getattr(self, "daily_save_status", None):
            self.daily_save_status.config(text=f"📱 마지막 성공 {last_success}")

    def open_google_sync_dialog(self):
        """구글 웹 앱 URL 설정 대화상자"""
        if is_development():
            self.trigger_mobile_sync()
            return
        import tkinter.simpledialog as sd
        from tkinter import messagebox
        from site_apps.central.src.sync_google_sheet import load_sync_config, save_sync_config
        cfg = load_sync_config()
        current_url = cfg.get("web_app_url", "")
        new_url = sd.askstring(
            "구글 클라우드 웹 앱 URL 설정",
            "Google Apps Script에서 배포한 웹 앱 URL을 입력하세요:\n(예: https://script.google.com/macros/s/.../exec)",
            initialvalue=current_url,
            parent=self.root
        )
        if new_url is not None:
            cfg["web_app_url"] = new_url.strip()
            if save_sync_config(cfg):
                messagebox.showinfo("설정 완료", "구글 클라우드 웹 앱 URL이 성공적으로 저장되었습니다.")
                if new_url.strip():
                    self.trigger_mobile_sync(show_msg=True)
            else:
                messagebox.showerror(
                    "설정 저장 실패", "동기화 설정을 저장하지 못했습니다. 저장 경로의 접근 권한을 확인해 주세요.",
                    parent=self.root,
                )

    def trigger_mobile_sync(self, show_msg=True):
        """사용자가 '📱 모바일 동기화' 버튼 클릭 시 즉시 수동 동기화 실행"""
        from tkinter import messagebox

        if is_development():
            if show_msg:
                from tkinter import messagebox
                messagebox.showinfo('개발용', '운영 클라우드 동기화가 차단되어 있습니다. 테스트 모바일은 http://127.0.0.1:8001 을 사용하세요.')
            return
        try:
            from site_apps.central.src.sync_google_sheet import sync_all_central_sources, load_sync_config
            cfg = load_sync_config()
            if not cfg.get("web_app_url") and show_msg:
                from tkinter import messagebox
                if messagebox.askyesno("구글 웹 앱 URL 미등록", "구글 클라우드 웹 앱 URL이 아직 등록되지 않았습니다.\n지금 URL을 등록하여 24시간 연동을 활성화하시겠습니까?"):
                    self.open_google_sync_dialog()
                    return

            res = sync_all_central_sources()
            if res.get("status") == "busy":
                if show_msg:
                    messagebox.showinfo("모바일 동기화", res["message"])
                return
            self._apply_sync_result(res)
            if res.get("status") != "success":
                if show_msg:
                    from tkinter import messagebox
                    messagebox.showerror("동기화 오류", res.get("message", "모바일 동기화에 실패했습니다."))
                return
            added = res.get("added_count", 0)
            if show_msg:
                from tkinter import messagebox
                notify = messagebox.showwarning if res.get('conflict_count', 0) else messagebox.showinfo
                notify('모바일 동기화 결과', res.get('message', '동기화가 완료되었습니다.'))
        except Exception as ex:
            if show_msg:
                from tkinter import messagebox
                messagebox.showerror("동기화 오류", f"동기화 중 오류가 발생했습니다:\n{ex}")

    def _start_periodic_sync(self, startup=False):
        """백그라운드 스레드에서 모바일 신규 저장 내역 감지"""
        if is_development():
            return
        def worker():
            next_delay = 30000
            started = perf_counter()
            try:
                from site_apps.central.src.sync_google_sheet import sync_all_central_sources
                if startup:
                    from site_apps.central.src.sync_google_sheet import load_sync_config
                    config = load_sync_config()
                    self.root.after(0, self._restore_last_sync_status, config.get("last_sync_time", ""))
                    if not config.get("auto_sync_on_startup", True):
                        next_delay = 15000
                        return
                res = sync_all_central_sources()
                if res.get("status") == "busy":
                    return
                self.root.after(0, self._apply_sync_result, res)
            except Exception as exc:
                self.root.after(0, self._on_periodic_sync_error, str(exc))
            finally:
                if startup:
                    print(f"[중앙지사 모바일] 시작 동기화 처리: {perf_counter() - started:.2f}초")
                try:
                    self.root.after(next_delay, self._start_periodic_sync)
                except Exception:
                    pass

        threading.Thread(target=worker, daemon=True).start()

    def _on_periodic_sync_error(self, message):
        """백그라운드 동기화 실패를 숨기지 않고 상태 영역과 콘솔에 표시한다."""
        if hasattr(self, 'daily_save_status') and self.daily_save_status:
            text = "📱 모바일 동기화 오류"
            last_success = getattr(self, "_last_sync_success_at", "")
            if last_success:
                text += f" · 마지막 성공 {last_success}"
            self.daily_save_status.config(text=text, foreground="red")
        print(f"[중앙지사 모바일] 백그라운드 동기화 오류: {message}")

    def _apply_sync_result(self, result):
        """Refresh changed ledgers without replacing the current entry form."""
        added = result.get('added_count', 0)
        updated = result.get('updated_count', 0)
        deleted = result.get('deleted_count', 0)
        conflicts = result.get('conflict_count', 0)
        if result.get("last_success_at"):
            self._last_sync_success_at = result["last_success_at"]
            self.refresh_operating_data_status()
        if added or updated or deleted:
            self.load_data()
            for name in ('update_daily_usage_view', 'update_recent_entries_view',
                         'update_stock_view', 'update_transaction_view', 'update_monthly_usage_view'):
                refresh = getattr(self, name, None)
                if callable(refresh):
                    refresh()
        if result.get("status") == "error":
            self._on_periodic_sync_error(result.get("message", "모바일 동기화 실패"))
            return
        if hasattr(self, 'daily_save_status') and self.daily_save_status:
            text = f'📱 동기화: 추가 {added} · 수정 {updated} · 삭제 {deleted}'
            if conflicts:
                text += f' · 식별 충돌 {conflicts}건 보류 (수동 확인 필요)'
            last_success = getattr(self, "_last_sync_success_at", "")
            if last_success:
                text += f" · 마지막 성공 {last_success}"
            self.daily_save_status.config(text=text, foreground='#A33A00' if conflicts else 'green')

    def _on_periodic_sync_found(self, count):
        """신규 모바일 데이터가 감지되었을 때 UI 자동 갱신"""
        try:
            self.load_data()
            if hasattr(self, 'update_daily_usage_view'):
                self.update_daily_usage_view()
            if hasattr(self, 'daily_save_status') and self.daily_save_status:
                self.daily_save_status.config(text=f"📱 모바일 신규 {count}건 자동 반영됨", foreground="green")
            print(f"[중앙지사 모바일] 백그라운드 자동 동기화 완료: {count}건 반영")
        except Exception as ex:
            print(f"[중앙지사 모바일] UI 갱신 실패: {ex}")

def main():
    from tkinter import messagebox
    from site_apps.central.src.tk_startup import create_root

    root = create_root()
    lease = None
    if not is_development():
        try:
            from site_apps.central.src.data_sync import get_data_dir
            from site_apps.central.src.operation_lock import OperationLease

            lease = OperationLease(get_data_dir()).acquire()
        except Exception as error:
            messagebox.showerror("중앙지사 앱 실행 중단", str(error), parent=root)
            root.destroy()
            return

    app = CentralMaterialManager(root)

    consecutive_refresh_errors = 0

    def refresh_operation_lease():
        nonlocal consecutive_refresh_errors
        if lease is None:
            return
        try:
            if not lease.refresh():
                messagebox.showerror(
                    "공유 실행 잠금 해제",
                    "공유 실행 잠금을 잃어 데이터 보호를 위해 앱을 종료합니다.",
                    parent=root,
                )
                root.destroy()
                return
            consecutive_refresh_errors = 0
        except Exception as error:
            consecutive_refresh_errors += 1
            if consecutive_refresh_errors < 3:
                root.after(60000, refresh_operation_lease)
                return
            messagebox.showerror(
                "공유 저장소 연결 오류",
                f"공유 실행 잠금을 갱신하지 못했습니다.\n{error}",
                parent=root,
            )
            root.destroy()
            return
        root.after(60000, refresh_operation_lease)

    if lease is not None:
        root.after(60000, refresh_operation_lease)
    try:
        root.mainloop()
    except KeyboardInterrupt:
        try:
            root.destroy()
        except Exception:
            pass
    finally:
        if lease is not None:
            lease.release()

if __name__ == '__main__':
    main()
