"""
한국지역난방공사 중앙지사 24시간 모바일 클라우드(Google Apps Script / Sheets) 동기화 유틸리티
- 퇴근 후 또는 외부에서 스마트폰으로 구글 스프레드시트에 저장된 작업일보 내역을
  사무실 PC의 Material_Inventory.xlsx DailyUsage 시트로 가져와 동기화합니다.
- 중복 저장을 방지하기 위해 EntryTime 및 (Date, User, 검사방법, 수량, 관경) 복합키를 검증합니다.
"""

import hashlib
import json
import logging
import os
import shutil
import tempfile
from collections import Counter
from threading import Lock
from contextlib import contextmanager
import urllib.request
import urllib.parse
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple, Any

import pandas as pd
from .runtime_profile import is_development, disabled_sync_result
from .runtime_config import resolve_runtime_config
from .data_sync import get_external_data_root, get_business_data_dir
from .services.work_handoff import save_origin

logger = logging.getLogger("central_sync")

CONFIG_PATH = Path(__file__).resolve().parent.parent / "data" / "google_sync_config.json"
DEFAULT_INVENTORY_PATH = Path(__file__).resolve().parent.parent / "data" / "Material_Inventory.xlsx"


def get_sync_inventory_path() -> Path:
    if get_external_data_root():
        return Path(get_business_data_dir()) / DEFAULT_INVENTORY_PATH.name
    return DEFAULT_INVENTORY_PATH


def _get_sync_config_path() -> Path:
    if get_external_data_root():
        return Path(get_business_data_dir()) / CONFIG_PATH.name
    return CONFIG_PATH

def _sync_state_path(inventory_path: Path) -> Path:
    """Return the per-database state used to recognize mobile deletions safely."""
    return inventory_path.with_name(".mobile_sync_state.json")


def _load_sync_state(inventory_path: Path) -> Dict[str, Any]:
    path = _sync_state_path(inventory_path)
    if not path.exists():
        return {"cloud_entry_times": []}
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        if isinstance(data, dict) and isinstance(data.get("cloud_entry_times"), list):
            return data
    except (OSError, ValueError, TypeError) as exc:
        logger.warning("모바일 동기화 상태 파일을 읽지 못했습니다: %s", exc)
    return {"cloud_entry_times": []}


def _inventory_version(path: Path):
    metadata = path.stat()
    return metadata.st_ino, metadata.st_size, metadata.st_mtime_ns


@contextmanager
def _atomic_output(target: Path, copy_existing=False, expected_version=None):
    with tempfile.NamedTemporaryFile(
        dir=target.parent, suffix=target.suffix, delete=False
    ) as stream:
        temporary = Path(stream.name)
    try:
        if copy_existing:
            shutil.copyfile(target, temporary)
        yield temporary
        if expected_version is not None and _inventory_version(target) != expected_version:
            raise RuntimeError("동기화 중 재고 원본이 변경되었습니다. 최신 자료로 다시 시도해 주세요.")
        os.replace(temporary, target)
    finally:
        temporary.unlink(missing_ok=True)


@contextmanager
def _inventory_output(target: Path, *, expected_version, copy_existing=False):
    """Record only the workbook this sync actually committed."""
    with _atomic_output(target, copy_existing=copy_existing,
                        expected_version=expected_version) as temporary:
        yield temporary
        # Hash the closed workbook before replacement so a later writer's
        # bytes cannot be attributed to this PC.
        digest = hashlib.sha256(temporary.read_bytes()).hexdigest()
    save_origin(target, digest)


def _save_sync_state(inventory_path: Path, cloud_entry_times: set) -> None:
    path = _sync_state_path(inventory_path)
    payload = {
        "cloud_entry_times": sorted(cloud_entry_times),
        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    with _atomic_output(path) as temporary:
        temporary.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

def get_all_inventory_paths() -> List[Path]:
    """중앙지사의 모든 재고 DB 경로 탐색 (로컬 및 Google Drive)"""
    if is_development():
        return [DEFAULT_INVENTORY_PATH] if DEFAULT_INVENTORY_PATH.exists() else []
    if get_external_data_root():
        path = get_sync_inventory_path()
        if not path.is_file():
            raise FileNotFoundError(f"중앙지사 운영 재고 파일이 없습니다: {path}")
        return [path]
    paths = []
    if DEFAULT_INVENTORY_PATH.exists():
        paths.append(DEFAULT_INVENTORY_PATH)

    try:
        from site_apps.central.src.data_sync import get_business_data_dir
        cloud_dir = get_business_data_dir()
        cloud_p = Path(cloud_dir) / "Material_Inventory.xlsx"
        if cloud_p.exists() and cloud_p not in paths:
            paths.append(cloud_p)
    except Exception:
        pass

    try:
        import ctypes
        bitmask = ctypes.windll.kernel32.GetLogicalDrives()
        drives = [chr(65 + i) for i in range(26) if (bitmask >> i) & 1]
        for d in ['G', 'F']:
            if d in drives:
                alt_p = Path(f"{d}:/내 드라이브/07_Antigravity/PMI_Data/central/data/Material_Inventory.xlsx")
                if alt_p.exists() and alt_p not in paths:
                    paths.append(alt_p)
    except Exception:
        pass

    return paths

def load_sync_config() -> dict:
    if is_development():
        return {'web_app_url': '', 'sheet_id': '', 'auto_sync_on_startup': False, 'last_sync_time': ''}
    config_path = _get_sync_config_path()
    if config_path.exists():
        try:
            with config_path.open("r", encoding="utf-8") as f:
                return json.load(f)
        except Exception as e:
            logger.warning(f"설정 파일 읽기 오류: {e}")
    return {
        "web_app_url": "",
        "sheet_id": "",
        "auto_sync_on_startup": True,
        "last_sync_time": ""
    }

def save_sync_config(cfg: dict) -> bool:
    try:
        config_path = _get_sync_config_path()
        config_path.parent.mkdir(parents=True, exist_ok=True)
        with _atomic_output(config_path) as temporary, temporary.open("w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
        return True
    except Exception as e:
        logger.error(f"설정 파일 저장 실패: {e}")
        return False

def fetch_records_from_web_app(web_app_url: str) -> Tuple[List[str], List[Dict[str, Any]]]:
    """Google Apps Script 배포 URL (Web App)에서 전체 레코드 획득"""
    if is_development():
        raise RuntimeError(disabled_sync_result()['message'])
    if not web_app_url:
        raise ValueError("Google Apps Script 배포 웹 앱 URL이 지정되지 않았습니다.")

    url = web_app_url.strip()
    delimiter = "&" if "?" in url else "?"
    sync_url = f"{url}{delimiter}api=sync"

    req = urllib.request.Request(
        sync_url,
        headers={"User-Agent": "Central-Office-PC/1.0"}
    )

    last_err = None
    for attempt in range(2):
        try:
            with urllib.request.urlopen(req, timeout=45) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            break
        except (TimeoutError, OSError) as err:
            last_err = err
            if attempt == 0 and "timed out" in str(err).lower():
                continue
            raise
    else:
        raise last_err

    if data.get("status") != "success":
        raise RuntimeError(f"클라우드 API 반환 오류: {data.get('detail', 'Unknown error')}")

    headers = data.get("headers")
    rows = data.get("rows")
    if (
        not isinstance(headers, list) or "EntryTime" not in headers
        or not isinstance(rows, list)
        or any(not isinstance(row, dict) or "EntryTime" not in row for row in rows)
    ):
        raise ValueError("클라우드 일보 응답에 입력 시각 또는 작업 목록이 없습니다.")
    return headers, rows

def _normalized_entry_time(value):
    """Cloud timestamps omit Excel's fractional seconds for the same entry."""
    if value is None or pd.isna(value):
        return ''
    text = str(value).strip()
    if text.lower() in ('', 'nan', 'nat', 'none'):
        return ''
    try:
        return pd.Timestamp(value).floor('s').strftime('%Y-%m-%d %H:%M:%S')
    except (ValueError, TypeError):
        return text


def _sync_content_key(row):
    """Compare work identity as well as time, with Excel/cloud numeric parity."""
    def text(key):
        v = row.get(key, '')
        return '' if v is None or pd.isna(v) else str(v).strip()
    def number(value):
        try:
            return format(float(str(value).replace(',', '')), '.12g')
        except (ValueError, TypeError):
            return ''
    quantity = next((row.get(k) for k in ('Usage', '검사량', '수량')
                     if number(row.get(k)) not in ('', '0', 'nan')), 0)
    return repr((text('Date').partition(' ')[0], text('Site'), text('User'),
                 text('검사방법').upper(), number(quantity), text('관경(Inch)'),
                 text('장비명'), number(row.get('단가', 0))))


def _prune_old_backups(backup_dir: Path, max_keep: int = 30) -> int:
    """파일명에 기록된 생성 시각 기준으로 일반 동기화 백업을 보존한다."""
    if not backup_dir.is_dir() or max_keep < 1:
        return 0
    try:
        timestamp_pattern = "[0-9]" * 8 + "_" + "[0-9]" * 6
        backups = sorted(
            (path for path in backup_dir.glob(f"Material_Inventory_pre_sync_{timestamp_pattern}.xlsx")
             if path.is_file()),
            key=lambda path: path.name,
            reverse=True,
        )
    except OSError as error:
        logger.warning("Inventory sync backup scan failed (%s)", type(error).__name__)
        return 0
    removed = 0
    failed = 0
    for old_file in backups[max_keep:]:
        try:
            old_file.unlink()
            removed += 1
        except OSError:
            failed += 1
    if failed:
        logger.warning("Inventory sync could not prune %d backup(s)", failed)
    return removed


def sync_records_to_excel(
    rows: List[Dict[str, Any]],
    inventory_path: Optional[Path] = None
) -> Dict[str, Any]:
    """구글 시트에서 가져온 레코드들을 로컬/클라우드 Material_Inventory.xlsx의 DailyUsage에 추가"""
    target_path = Path(inventory_path) if inventory_path else get_sync_inventory_path()
    if not target_path.exists():
        raise FileNotFoundError(f"재고 파일이 존재하지 않습니다: {target_path}")

    # 엑셀 파일 읽기
    inventory_version = _inventory_version(target_path)
    with pd.ExcelFile(target_path) as excel_file:
        all_sheets = {sheet: excel_file.parse(sheet) for sheet in excel_file.sheet_names}

    if "DailyUsage" not in all_sheets:
        raise ValueError("Material_Inventory.xlsx에 DailyUsage 시트가 없습니다.")

    daily_df = all_sheets["DailyUsage"].copy()

    # 기존 행들의 고유 키 집합 생성 (중복 방지)
    existing_keys = set()
    known_ids = set()
    legacy_keys = set()
    for _, row in daily_df.iterrows():
        entry_time = _normalized_entry_time(row.get("EntryTime", ""))
        date_str = str(row.get("Date", "")).split()[0].strip()
        user_str = str(row.get("User", "")).strip()
        method_str = str(row.get("검사방법", "")).strip()
        qty_str = str(row.get("수량", row.get("Usage", 0))).strip()
        pipe_str = str(row.get("관경(Inch)", row.get("규격", ""))).strip()

        if entry_time and entry_time != "nan":
            existing_keys.add(f"TIME:{entry_time}|{_sync_content_key(row)}")
        composite_key = f"COMP:{_sync_content_key(row)}"
        if not entry_time:
            existing_keys.add(composite_key)
        client_id = _client_request_id(row)
        if client_id:
            known_ids.add(client_id)
        else:
            legacy_keys.add(f"TIME:{entry_time}|{_sync_content_key(row)}" if entry_time else composite_key)

    new_rows = []
    skipped_count = 0

    for r in rows:
        entry_time = _normalized_entry_time(r.get("EntryTime", ""))
        date_str = str(r.get("Date", "")).split()[0].strip()
        user_str = str(r.get("User", "")).strip()
        method_str = str(r.get("검사방법", "")).strip()
        qty_str = str(r.get("수량", r.get("Usage", 0))).strip()
        pipe_str = str(r.get("관경(Inch)", r.get("규격", ""))).strip()

        time_key = f"TIME:{entry_time}|{_sync_content_key(r)}" if entry_time else None
        comp_key = f"COMP:{_sync_content_key(r)}"

        client_id = _client_request_id(r)
        key = time_key or comp_key
        duplicate = (client_id in known_ids or key in legacy_keys) if client_id else key in existing_keys
        if duplicate:
            skipped_count += 1
            continue

        new_rows.append(r)
        if client_id:
            known_ids.add(client_id)
        else:
            legacy_keys.add(key)
        if time_key:
            existing_keys.add(time_key)
        if not time_key:
            existing_keys.add(comp_key)

    if not new_rows:
        return {
            "status": "success",
            "added_count": 0,
            "skipped_count": skipped_count,
            "total_cloud_rows": len(rows),
            "message": f"동기화할 새로운 작업 내역이 없습니다. (이미 최신 상태 / 중복 {skipped_count}건 제외)"
        }

    new_df = pd.DataFrame(new_rows)
    if "ClientRequestID" in new_df and "ClientRequestID" not in daily_df:
        daily_df = daily_df.assign(ClientRequestID="")
    for col in daily_df.columns:
        if col not in new_df.columns:
            new_df[col] = None

    aligned_new_df = new_df[[col for col in daily_df.columns if col in new_df.columns]].copy()
    updated_daily_df = pd.concat([daily_df, aligned_new_df], ignore_index=True)

    all_sheets["DailyUsage"] = updated_daily_df

    # 원본 교체 전에 백업하고, 교체가 성공한 뒤 오래된 동기화 백업을 정리한다.
    backup_dir = target_path.parent / "backups"
    backup_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = backup_dir / f"Material_Inventory_pre_sync_{timestamp}.xlsx"
    shutil.copy2(target_path, backup_path)
    with _inventory_output(target_path, expected_version=inventory_version) as temporary, pd.ExcelWriter(temporary, engine="openpyxl") as writer:
        for sheet_name, df in all_sheets.items():
            df.to_excel(writer, sheet_name=sheet_name, index=False)

    _prune_old_backups(backup_dir, max_keep=30)

    return {
        "status": "success",
        "added_count": len(new_rows),
        "skipped_count": skipped_count,
        "total_cloud_rows": len(rows),
        "backup_path": str(backup_path),
        "message": f"총 {len(new_rows)}건의 클라우드 작업 내역이 PC 엑셀(DailyUsage)에 성공적으로 동기화되었습니다."
    }

def clean_record_for_json(record: Dict[str, Any]) -> Dict[str, Any]:
    """DataFrame 레코드를 JSON 직렬화 안전한 딕셔너리로 변환"""
    cleaned = {}
    for k, v in record.items():
        if k == "_PendingPcEdit":
            continue
        if pd.isna(v) or v is None:
            cleaned[k] = ""
        elif isinstance(v, (datetime, pd.Timestamp)):
            cleaned[k] = v.strftime("%Y-%m-%d %H:%M:%S")
        elif hasattr(v, 'item'):
            cleaned[k] = v.item()
        elif isinstance(v, float) and v.is_integer():
            cleaned[k] = int(v)
        else:
            cleaned[k] = v
    return cleaned

def push_record_to_web_app(
    record: Dict[str, Any],
    action: str = "update",
    original_entry_time: Optional[str] = None,
    web_app_url: Optional[str] = None
) -> Dict[str, Any]:
    """
    중앙지사 PC에서 작업 일보 수정/삭제/추가 내역을 Google Apps Script Web App에 실시간 Push
    """
    if is_development():
        return disabled_sync_result()
    cfg = load_sync_config()
    target_url = web_app_url or cfg.get("web_app_url")
    if not target_url:
        return {"status": "error", "message": "Google Apps Script 웹 앱 URL이 설정되지 않았습니다."}

    payload = {
        "action": action,
        "entry_time": str(original_entry_time or record.get("EntryTime", "")).split(".")[0].strip(),
        "row_data": clean_record_for_json(record)
    }
    client_req_id = _client_request_id(record)
    if client_req_id:
        payload["client_request_id"] = client_req_id

    try:
        try:
            import requests
            resp = requests.post(
                target_url,
                json=payload,
                headers={"User-Agent": "Central-Office-PC/1.0"},
                timeout=40,
                allow_redirects=True
            )
            data = resp.json()
        except ImportError:
            import json
            import urllib.request
            data_bytes = json.dumps(payload).encode('utf-8')
            req = urllib.request.Request(
                target_url,
                data=data_bytes,
                headers={"User-Agent": "Central-Office-PC/1.0", "Content-Type": "application/json"},
                method="POST"
            )
            with urllib.request.urlopen(req, timeout=40) as resp:
                data = json.loads(resp.read().decode('utf-8'))
        logger.info(f"중앙지사 구글 시트 Push 성공 ({action}): {data.get('message', '')}")
        return data
    except Exception as e:
        logger.error(f"중앙지사 구글 시트 Push 실패 ({action}): {e}")
        return {"status": "error", "message": str(e)}

def push_delete_to_web_app(
    entry_time: str,
    web_app_url: Optional[str] = None,
    client_request_id: Optional[str] = None,
) -> Dict[str, Any]:
    """
    중앙지사 PC에서 삭제된 작업 일보의 EntryTime을 Google Apps Script Web App에 전송하여 시트에서도 삭제
    """
    record = {"ClientRequestID": client_request_id} if client_request_id else {}
    return push_record_to_web_app(record, action="delete", original_entry_time=entry_time, web_app_url=web_app_url)

def push_batch_to_web_app(
    saves: Optional[List[Dict[str, Any]]] = None,
    updates: Optional[List[Dict[str, Any]]] = None,
    deletes: Optional[List[str]] = None,
    web_app_url: Optional[str] = None
) -> Dict[str, Any]:
    """
    Google Apps Script Web App에 일괄 동기화 요청
    (단건 표준 API를 순차 호출하여 모든 Apps Script 배포 버전과 100% 호환 보장)
    """
    if is_development():
        return disabled_sync_result()
    cfg = load_sync_config()
    target_url = web_app_url or cfg.get("web_app_url")
    if not target_url:
        return {"status": "error", "message": "Google Apps Script 웹 앱 URL이 설정되지 않았습니다."}

    deleted_cnt = 0
    updated_cnt = 0
    saved_cnt = 0
    errors = []

    # 1. 삭제 처리
    for d in (deletes or []):
        d_str = str(d).split(".")[0].strip()
        if d_str:
            res_del = push_delete_to_web_app(d_str, web_app_url=target_url)
            if res_del.get("status") == "success":
                deleted_cnt += 1
            else:
                errors.append(res_del.get("message") or res_del.get("detail") or f"삭제 실패: {d_str}")

    # 2. 수정 처리
    for u in (updates or []):
        u_time = str(u.get("EntryTime", "")).split(".")[0].strip()
        res_upd = push_record_to_web_app(u, action="update", original_entry_time=u_time, web_app_url=target_url)
        # Some deployed Apps Script versions cannot resolve ClientRequestID even
        # though the fetched cloud row contains it. Retry the same known cloud
        # row by EntryTime, but never turn a failed update into a blind insert.
        detail = str(res_upd.get("message") or res_upd.get("detail") or "")
        if (res_upd.get("status") != "success"
                and "수정할 일보 내역을 찾을 수 없습니다" in detail
                and _client_request_id(u)):
            by_time = dict(u)
            by_time["ClientRequestID"] = ""
            res_upd = push_record_to_web_app(
                by_time, action="update", original_entry_time=u_time, web_app_url=target_url
            )
        if res_upd.get("status") == "success":
            updated_cnt += 1
        else:
            errors.append(res_upd.get("message") or res_upd.get("detail") or f"수정 실패: {u_time}")

    # 3. 신규 추가 처리
    for s in (saves or []):
        res_sav = push_record_to_web_app(s, action="save", web_app_url=target_url)
        if res_sav.get("status") == "success":
            saved_cnt += 1
        else:
            errors.append(res_sav.get("message") or res_sav.get("detail") or "신규 저장 실패")

    return {
        "status": "error" if errors else "success",
        "added_count": saved_cnt,
        "updated_count": updated_cnt,
        "deleted_count": deleted_cnt,
        "errors": errors,
        "message": (
            f"동기화 일부 실패: {'; '.join(errors)}"
            if errors
            else f"동기화 완료 (추가: {saved_cnt}건, 수정: {updated_cnt}건, 삭제: {deleted_cnt}건)"
        )
    }


def record_for_cloud_update(local_record, cloud_record):
    """Address an update with the identifier that actually exists in cloud."""
    update = dict(local_record)
    cloud_entry_time = cloud_record.get("EntryTime")
    if cloud_entry_time is not None and not pd.isna(cloud_entry_time):
        update["EntryTime"] = cloud_entry_time
    cloud_client_id = _client_request_id(cloud_record)
    # Never send a stale local ID. An empty ID intentionally makes the web app
    # fall back to the cloud row's EntryTime.
    update["ClientRequestID"] = cloud_client_id
    return update

def mark_pc_edit(original, edited):
    """Keep the edit intent in the same atomic workbook save as the row."""
    if not _client_request_id(original):
        return
    if pd.notna(edited.get("Usage")):
        edited["수량"] = edited["검사량"] = edited["Usage"]
    pending = original.get("_PendingPcEdit")
    before = json.loads(pending) if isinstance(pending, str) and pending else {}
    old = clean_record_for_json(original)
    for key, value in clean_record_for_json(edited).items():
        if key in ("EntryTime", "입력시간", "ClientRequestHash", "ClientRequestID"):
            continue
        if value != old.get(key, ""):
            before.setdefault(key, old.get(key, ""))
    if before:
        edited["_PendingPcEdit"] = json.dumps(before, ensure_ascii=False)


def _flush_pc_edits(local_rows, cloud_rows, target_url, previous):
    def comparable(key, value):
        if pd.isna(value) or value == "":
            return ""
        if key == "Date":
            try:
                return pd.Timestamp(value).date().isoformat()
            except (TypeError, ValueError):
                return str(value).strip()
        try:
            return format(float(str(value).replace(",", "")), ".12g")
        except ValueError:
            return str(value).strip()

    confirmed_count = 0
    for row in local_rows:
        pending = row.get("_PendingPcEdit")
        if not isinstance(pending, str) or not pending:
            continue
        uid = _client_request_id(row)
        matches = [r for r in cloud_rows if _client_request_id(r) == uid]
        if not uid or sum(_client_request_id(r) == uid for r in local_rows) != 1:
            raise ValueError("수정할 PC 작업 ID를 확인하세요.")
        if not matches and "ID:" + uid not in previous:
            continue  # New PC job, not yet uploaded.
        if len(matches) != 1:
            raise ValueError("모바일 원본이 삭제되었거나 작업 ID가 중복됩니다. PC 수정을 보존했습니다.")
        remote = matches[0]
        update = dict(remote)
        fields = json.loads(pending)
        for key, initial in fields.items():
            if key not in remote or key not in row:
                continue
            current = comparable(key, remote[key])
            desired = comparable(key, row[key])
            if current == desired:
                continue
            if current != comparable(key, initial) and key in ("Date", "Usage", "Note", "검사구분"):
                raise ValueError(f"모바일에서도 {key} 값이 변경되어 수정을 보류했습니다.")
            update[key] = row[key]
        if update != remote:
            result = push_record_to_web_app(update, action="update",
                original_entry_time=remote["EntryTime"], web_app_url=target_url)
            if result.get("status") != "success":
                raise RuntimeError(result.get("message") or "모바일 수정 전송 실패")
            confirmed = [r for r in fetch_records_from_web_app(target_url)[1]
                         if _client_request_id(r) == uid]
            if len(confirmed) != 1:
                raise RuntimeError(f"모바일 수정 확인 실패: 해당 작업 ID가 {len(confirmed)}건입니다.")
            mismatches = [k for k in fields if k in update and k in row
                          and comparable(k, confirmed[0].get(k)) != comparable(k, update[k])]
            if mismatches:
                raise RuntimeError(f"모바일 수정 확인 실패 ({remote['EntryTime']}): {', '.join(mismatches)}")
            remote.update(confirmed[0])
        row["_PendingPcEdit"] = ""
        confirmed_count += 1
    return confirmed_count


def two_way_reconcile_with_web_app(
    inventory_path: Optional[Path] = None,
    web_app_url: Optional[str] = None
) -> Dict[str, Any]:
    """
    Google 스프레드시트와 PC 엑셀(DailyUsage) 간 완전 양방향(Two-way) 무손실 정합성 동기화
    1. 구글 시트의 신규 행을 PC 엑셀로 가져옴 (Pull)
    2. 구글 시트에서 수정된 행을 PC 엑셀에 제자리 반영 (Pull-Update)
    3. PC 엑셀에만 있는 행이나 수정된 행을 구글 시트로 밀어넣음 (Push)
    """
    if is_development():
        return disabled_sync_result()
    cfg = load_sync_config()
    target_url = web_app_url or cfg.get("web_app_url")
    if not target_url:
        return {"status": "error", "message": "Google Apps Script URL 미설정"}

    target_path = Path(inventory_path) if inventory_path else get_sync_inventory_path()
    if not target_path.exists():
        return {"status": "error", "message": f"재고 파일이 존재하지 않습니다: {target_path}"}

    applied = {"added_count": 0, "pulled_count": 0, "updated_count": 0, "deleted_count": 0}
    try:
        # 1. 구글 시트 전체 레코드 가져오기
        headers, cloud_rows = fetch_records_from_web_app(target_url)

        # 2. 엑셀 파일 읽기
        inventory_version = _inventory_version(target_path)
        with pd.ExcelFile(target_path) as ef:
            all_sheets = {sheet: ef.parse(sheet) for sheet in ef.sheet_names}

        if "DailyUsage" not in all_sheets:
            return {"status": "error", "message": "DailyUsage 시트가 없습니다."}

        daily_df = all_sheets["DailyUsage"].copy()
        local_rows = daily_df.to_dict(orient="records") if not daily_df.empty else []
        previous_cloud_times = set(_load_sync_state(target_path).get("cloud_entry_times", []))
        if any(key.startswith("ID:") for key in previous_cloud_times) and "ClientRequestID" not in headers:
            raise ValueError("모바일 응답에 작업 ID 열이 없어 기존 기록을 보호하기 위해 동기화를 중단했습니다.")

        edits_applied = _flush_pc_edits(local_rows, cloud_rows, target_url, previous_cloud_times)

        def get_keys(r):
            entry_time = _normalized_entry_time(r.get('EntryTime'))
            time_key = f"TIME:{entry_time}" if entry_time else None
            client_id = _client_request_id(r)
            comp_key = f"ID:{client_id}" if client_id else f"COMP:{entry_time}|{_sync_content_key(r)}"
            return time_key, comp_key

        def same_job(left, right):
            # Quantity, price and notes may be edited. Different sites/methods
            # must never be treated as edits merely because seconds coincide.
            def identity(row):
                return tuple('' if pd.isna(row.get(k)) else str(row.get(k, '')).strip()
                             for k in ('Site', 'User', '검사방법', '검사구분')) + (str(row.get('Date', '')).split()[0],)
            return identity(left) == identity(right)

        def matching_record(record, candidates):
            client_id = _client_request_id(record)
            if client_id:
                same_id = [row for row in candidates if _client_request_id(row) == client_id]
                if same_id:
                    return same_id[0] if len(same_id) == 1 else None
                candidates = [row for row in candidates if not _client_request_id(row)]
            content = _sync_content_key(record)
            exact = [row for row in candidates if _sync_content_key(row) == content]
            if len(exact) == 1:
                return exact[0]
            matches = [row for row in candidates if same_job(row, record)]
            key, _ = get_keys(record)
            ambiguous = any(sum(same_job(row, record) for row in groups.get(key, [])) > 1
                            for groups in (local_groups, cloud_groups))
            return matches[0] if len(matches) == 1 and not ambiguous else None

        def time_groups(records):
            groups = {}
            for row in records:
                key, _ = get_keys(row)
                if key:
                    groups.setdefault(key, []).append(row)
            return groups

        local_groups = time_groups(local_rows)
        cloud_groups = time_groups(cloud_rows)
        sync_conflicts = 0

        local_keys = set()
        local_time_map = {}
        for r in local_rows:
            tk, ck = get_keys(r)
            if tk:
                local_keys.add(tk)
                local_time_map[tk] = r
            local_keys.add(ck)

        cloud_keys = set()
        cloud_time_map = {}
        for r in cloud_rows:
            tk, ck = get_keys(r)
            if tk:
                cloud_keys.add(tk)
                cloud_time_map[tk] = r
            cloud_keys.add(ck)

        current_cloud_times = set(_deletion_keys(cloud_rows))

        # Only infer a mobile deletion for rows observed in the previous successful
        # cloud snapshot. The first sync preserves every PC row to avoid data loss.
        mobile_deleted_times = previous_cloud_times - current_cloud_times
        mobile_deleted_count = 0
        if mobile_deleted_times:
            local_id_counts = Counter(filter(None, map(_client_request_id, local_rows)))
            retained_rows = []
            for row in local_rows:
                key = inventory_deletion_key(row)
                if key.startswith("ID:"):
                    ambiguous = local_id_counts[key[3:]] > 1
                else:
                    ambiguous = len(local_groups.get(f"TIME:{key}", [])) > 1
                if key not in mobile_deleted_times or ambiguous:
                    retained_rows.append(row)
            if len(retained_rows) != len(local_rows):
                mobile_deleted_count = len(local_rows) - len(retained_rows)
                local_rows = retained_rows
                all_sheets["DailyUsage"] = pd.DataFrame(local_rows, columns=daily_df.columns)
                backup_dir = target_path.parent / "backups"
                backup_dir.mkdir(parents=True, exist_ok=True)
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                shutil.copy2(target_path, backup_dir / f"Material_Inventory_pre_mobile_delete_{timestamp}.xlsx")
                with _inventory_output(target_path, expected_version=inventory_version) as temporary, pd.ExcelWriter(temporary, engine="openpyxl") as writer:
                    for sheet_name, frame in all_sheets.items():
                        frame.to_excel(writer, sheet_name=sheet_name, index=False)
                applied["deleted_count"] = mobile_deleted_count
                inventory_version = _inventory_version(target_path)

                local_keys = set()
                local_time_map = {}
                for row in local_rows:
                    tk, ck = get_keys(row)
                    if tk:
                        local_keys.add(tk)
                        local_time_map[tk] = row
                    local_keys.add(ck)

        # A. 구글 시트의 변경사항 -> PC 엑셀로 동기화 (신규 추가: Pull / 수정 갱신: Pull-Update)
        to_pull = []
        excel_modified = bool(edits_applied)
        updated_count = edits_applied

        def _norm_val(val):
            if pd.isna(val) or val is None:
                return ""
            s = str(val).strip()
            if s.lower() in ("nan", "none"):
                return ""
            try:
                f = float(s.replace(",", ""))
                return str(int(f)) if f.is_integer() else str(f)
            except ValueError:
                return s

        for cr in cloud_rows:
            tk, ck = get_keys(cr)
            lr = matching_record(cr, local_groups.get(tk, [])) if tk else None
            if lr is not None:
                # 이미 존재하는 행: 클라우드에서 수정된 필드가 있으면 로컬 엑셀 행을 클라우드 값으로 업데이트
                row_changed = False
                quantity_key = next((key for key in ('수량', '검사량', 'Usage')
                                     if key in cr and _norm_val(cr[key]) != ''), None)
                # Always use the same authoritative cloud column on every pass.
                # A stale secondary alias is not a new quantity edit. Legacy
                # schema-default zero remains untouched unless the primary
                # column changed from a nonzero value (an explicit clear).
                if (quantity_key == '수량' and _norm_val(cr['수량']) == '0'
                        and _norm_val(lr.get('수량')) in ('', '0')
                        and any(_norm_val(lr.get(k)) not in ('', '0')
                                for k in ('검사량', 'Usage'))):
                    quantity_key = None
                if _client_request_id(cr) and not _client_request_id(lr):
                    lr["ClientRequestID"] = _client_request_id(cr)
                    row_changed = True
                for col in ["수량", "단가", "검사방법", "User", "검사품명", "Note", "DailyMemo", "Site", "업체명", "발주처", "관경(Inch)", "규격", "출장비", "검사비", "핫태핑차수", "핫태핑개소", "핫태핑관경"]:
                    if col in cr and _norm_val(lr.get(col)) != _norm_val(cr.get(col)):
                        if (col == "DailyMemo"
                                and _norm_val(lr.get("DailyMemo")) == ""
                                and _norm_val(cr.get("DailyMemo")) == _norm_val(cr.get("Note"))):
                            continue
                        lr[col] = cr[col]
                        row_changed = True
                is_rt_rep = (
                    str(cr.get('검사방법', lr.get('검사방법', ''))).strip().upper() == 'RT'
                    and str(cr.get('검사구분', lr.get('검사구분', ''))).strip().upper() == 'REP'
                )
                if quantity_key is not None and not is_rt_rep:
                    quantity = cr[quantity_key]
                    fields = ['수량', '검사량', 'Usage']
                    if str(cr.get('검사방법', lr.get('검사방법', ''))).strip().upper() == 'RT':
                        fields.append('FilmCount')
                    for field in fields:
                        if _norm_val(lr.get(field)) != _norm_val(quantity):
                            lr[field] = quantity
                            row_changed = True
                if row_changed:
                    excel_modified = True
                    updated_count += 1
            elif ck in local_keys:
                continue
            else:
                to_pull.append(cr)

        pulled_cnt = 0
        if excel_modified:
            # 수정된 로컬 행들을 엑셀에 다시 저장
            with pd.ExcelFile(target_path) as ef:
                all_sheets = {sheet: ef.parse(sheet) for sheet in ef.sheet_names}
            all_sheets["DailyUsage"] = pd.DataFrame(local_rows)
            with _inventory_output(target_path, copy_existing=True, expected_version=inventory_version) as temporary:
                with pd.ExcelWriter(temporary, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                    all_sheets["DailyUsage"].to_excel(writer, sheet_name="DailyUsage", index=False)
            applied["updated_count"] = updated_count
            logger.info("모바일 수정 사항이 로컬 엑셀 행에 제자리 갱신되었습니다.")

        # Append new jobs after in-place updates; otherwise replacing the old
        # local snapshot would discard the newly pulled rows.
        if to_pull:
            res_p = sync_records_to_excel(to_pull, inventory_path=target_path)
            pulled_cnt = res_p.get("added_count", 0)
            applied.update(added_count=pulled_cnt, pulled_count=pulled_cnt)

        # B. PC에만 있는 행 -> 구글 시트로 밀어넣기 (Push)
        to_push_saves = []
        to_push_updates = []

        for r in local_rows:
            tk, ck = get_keys(r)
            if not tk:
                if ck not in cloud_keys:
                    to_push_saves.append(r)
                continue

            if _client_request_id(r) and ck in cloud_keys and not any(
                    _client_request_id(peer) == _client_request_id(r) for peer in cloud_groups.get(tk, [])):
                # An existing ID must never be inserted again under a different timestamp.
                sync_conflicts += 1
                continue
            if tk not in cloud_keys or (_client_request_id(r) and ck not in cloud_keys
                    and all(_client_request_id(peer) for peer in cloud_groups.get(tk, []))):
                to_push_saves.append(r)
            else:
                # 존재하는 행: 주요 필드 수정 여부 비교
                cr = matching_record(r, cloud_groups.get(tk, []))
                if cr is not None:
                    is_modified = False
                    for check_col in ["수량", "단가", "검사방법", "User", "검사품명", "Note", "DailyMemo", "Site", "업체명", "발주처", "관경(Inch)", "규격", "출장비", "검사비", "핫태핑차수", "핫태핑개소", "핫태핑관경"]:
                        if check_col == "발주처" and "발주처" not in cr:
                            continue
                        if (check_col == "DailyMemo"
                                and _norm_val(r.get("DailyMemo")) == ""
                                and _norm_val(cr.get("DailyMemo")) == _norm_val(cr.get("Note"))):
                            continue
                        if _norm_val(r.get(check_col)) != _norm_val(cr.get(check_col)):
                            is_modified = True
                            break
                    if is_modified:
                        has_unique_id = bool(_client_request_id(r) and _client_request_id(r) == _client_request_id(cr))
                        if has_unique_id or len(cloud_groups.get(tk, [])) == 1:
                            to_push_updates.append(record_for_cloud_update(r, cr))
                        else:
                            sync_conflicts += 1
                else:
                    # The cloud API addresses updates by seconds only. Preserve
                    # the PC row instead of overwriting a different cloud job.
                    sync_conflicts += 1

        pushed_cnt = 0
        if to_push_saves or to_push_updates:
            res_batch = push_batch_to_web_app(saves=to_push_saves, updates=to_push_updates, web_app_url=target_url)
            pushed_cnt = res_batch.get("added_count", 0) + res_batch.get("updated_count", 0)
            if res_batch.get("status") != "success":
                return {
                    **applied,
                    "status": "error",
                    "message": res_batch.get("message", "모바일 클라우드 전송에 실패했습니다."),
                    "pulled_count": pulled_cnt,
                    "pushed_count": pushed_cnt,
                }

        _save_sync_state(target_path, current_cloud_times)
        if target_path.resolve() == get_sync_inventory_path().resolve():
            cfg["last_sync_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            if not save_sync_config(cfg):
                return {**applied, "status": "error", "message": "동기화 데이터를 반영했지만 마지막 동기화 시각을 저장하지 못했습니다."}

        return {
            "status": "success",
            "pulled_count": pulled_cnt,
            "pushed_count": pushed_cnt,
            "deleted_count": mobile_deleted_count,
            "updated_count": updated_count,
            "conflict_count": sync_conflicts,
            "added_count": pulled_cnt,
            "message": (
                "구글 스프레드시트 양방향 동기화 완료 "
                f"(가져옴: {pulled_cnt}건, 밀어넣음: {pushed_cnt}건, "
                f"수정: {updated_count}건, 모바일 삭제 반영: {mobile_deleted_count}건, 식별 충돌 보류: {sync_conflicts}건)"
            )
        }
    except Exception as e:
        logger.error(f"양방향 동기화 오류: {e}")
        return {**applied, "status": "error", "message": f"양방향 동기화 오류: {e}"}

def run_sync(web_app_url: Optional[str] = None, inventory_path: Optional[Path] = None) -> Dict[str, Any]:
    """통합 동기화 실행 함수 (완전 양방향 지원)"""
    if is_development():
        return disabled_sync_result()
    cfg = load_sync_config()
    target_url = web_app_url or cfg.get("web_app_url")
    if not target_url:
        return {
            "status": "error",
            "message": "Google Apps Script 배포 웹 앱 URL이 설정되지 않았습니다. google_sync_config.json에 등록하세요."
        }

    return two_way_reconcile_with_web_app(inventory_path=inventory_path, web_app_url=target_url)

def sync_local_and_drive_files() -> Dict[str, Any]:
    """로컬 Material_Inventory.xlsx와 Google Drive의 파일 간 DailyUsage 양방향 무손실 동기화"""
    if is_development():
        return disabled_sync_result()
    paths = get_all_inventory_paths()
    if len(paths) < 2:
        return {
            "status": "success",
            "added_count": 0,
            "message": "단일 데이터베이스 모드 (구글 드라이브 미연결)"
        }

    p1, p2 = paths[0], paths[1]
    try:
        with pd.ExcelFile(p1) as f1:
            df1 = f1.parse("DailyUsage") if "DailyUsage" in f1.sheet_names else pd.DataFrame()
        with pd.ExcelFile(p2) as f2:
            df2 = f2.parse("DailyUsage") if "DailyUsage" in f2.sheet_names else pd.DataFrame()

        rows1 = df1.to_dict(orient="records") if not df1.empty else []
        rows2 = df2.to_dict(orient="records") if not df2.empty else []

        res1 = sync_records_to_excel(rows2, inventory_path=p1)
        res2 = sync_records_to_excel(rows1, inventory_path=p2)

        total_added = res1.get("added_count", 0) + res2.get("added_count", 0)
        return {
            "status": "success",
            "added_count": total_added,
            "message": f"중앙지사 로컬 및 구글 드라이브 동기화 완료 (추가: {total_added}건)"
        }
    except Exception as e:
        logger.error(f"로컬/드라이브 동기화 실패: {e}")
        return {"status": "error", "message": str(e), "added_count": 0}

_CENTRAL_SYNC_LOCK = Lock()


@contextmanager
def queue_inventory_deletions(inventory_path, entry_times):
    """Record deletion intents before the local save, under the sync lock."""
    if is_development() or not entry_times or not inventory_path:
        yield
        return
    if not _CENTRAL_SYNC_LOCK.acquire(blocking=False):
        raise RuntimeError("모바일 동기화가 진행 중입니다. 완료 후 삭제를 다시 시도해 주세요.")
    try:
        path = Path(inventory_path).with_name(".mobile_pending_deletes.json")
        pending = _load_pending_deletes(path)
        _write_pending_deletes(path, pending | set(entry_times))
        yield
    finally:
        _CENTRAL_SYNC_LOCK.release()


def _load_pending_deletes(path):
    try:
        entries = json.loads(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        return set()
    if not isinstance(entries, list) or not all(isinstance(value, str) and value for value in entries):
        raise ValueError("모바일 삭제 대기열 형식이 올바르지 않습니다.")
    return set(entries)


def _write_pending_deletes(path, pending):
    with _atomic_output(path) as temporary:
        temporary.write_text(json.dumps(sorted(pending), ensure_ascii=False), encoding="utf-8")


def _client_request_id(row):
    client_id = row.get("ClientRequestID")
    if client_id is not None and not pd.isna(client_id) and str(client_id).strip():
        return str(client_id).strip()
    return ""


def _legacy_row_key(row):
    return "ROW:" + _normalized_entry_time(row.get("EntryTime")) + "|" + _sync_content_key(row)


def inventory_deletion_key(row, daily=None):
    client_id = _client_request_id(row)
    if client_id:
        return f"ID:{client_id}"
    stamp = _normalized_entry_time(row.get("EntryTime"))
    if stamp and daily is not None:
        same = daily[daily["EntryTime"].map(_normalized_entry_time) == stamp]
        if len(same) > 1:
            return _legacy_row_key(row)
    return stamp


def _deletion_keys(rows):
    keys = []
    for row in rows:
        entry_time = _normalized_entry_time(row.get("EntryTime"))
        key = inventory_deletion_key(row)
        if entry_time:
            keys.append(entry_time)
        if key and key != entry_time:
            keys.append(key)
    return keys


def _inventory_entry_times(inventory):
    daily = pd.read_excel(inventory, sheet_name="DailyUsage")
    if daily.empty and "EntryTime" not in daily:
        return set()
    rows = daily.to_dict("records")
    return set(_deletion_keys(rows)) | {_legacy_row_key(r) for r in rows if not _client_request_id(r)}


def _validate_pending_deletes_across_inventories(inventories):
    for inventory in inventories:
        pending = _load_pending_deletes(inventory.with_name(".mobile_pending_deletes.json"))
        if not pending:
            continue
        deleted = pending - _inventory_entry_times(inventory)
        for other in inventories:
            if other != inventory and deleted and deleted & _inventory_entry_times(other):
                raise RuntimeError("다른 재고 사본에 삭제 대상 기록이 남아 있어 동기화를 보류했습니다.")


def _resolve_legacy_delete(inventory, key, cloud, web_app_url):
    # A timestamp alone cannot distinguish the deleted row from its replacement.
    stamp = key[4:].split("|", 1)[0]
    def group(rows):
        return [r for r in rows if _normalized_entry_time(r.get("EntryTime")) == stamp]

    local = group(pd.read_excel(inventory, sheet_name="DailyUsage").to_dict("records"))
    remote = group(cloud)
    if any(_client_request_id(r) for r in local + remote) or len(remote) > 1 or len(local) > 1:
        raise RuntimeError(f"Ambiguous mobile records: {stamp}")
    if local and _legacy_row_key(local[0]) == key:
        raise RuntimeError(f"Deleted row still present: {stamp}")
    if not remote:
        if local:
            raise RuntimeError(f"Cannot verify mobile replacement: {stamp}")
        return
    if local and _legacy_row_key(remote[0]) == _legacy_row_key(local[0]):
        return  # Already applied, including retry after a lost response.
    if _legacy_row_key(remote[0]) != key:
        raise RuntimeError(f"Mobile record changed: {stamp}")
    if not local:
        result = push_delete_to_web_app(stamp, web_app_url=web_app_url)
    else:
        survivor = local[0]
        for field in ("Date", "Site", "User", "검사방법", "검사품명", "업체명", "규격", "장비명"):
            left, right = ("" if pd.isna(v) else str(v).strip()
                           for v in (survivor.get(field), remote[0].get(field)))
            if field == "Date":
                left, right = left[:10], right[:10]
            if left != right:
                raise RuntimeError(f"Different jobs at {stamp}")
        update = dict(remote[0])
        for field in ("Usage", "Note", "검사량", "검사비", "환산물량", "재료비", "인건비", "제경비", "기술료", "수량"):
            if field in survivor and pd.notna(survivor[field]):
                update[field] = survivor[field]
        if "PAD(" in str(survivor.get("Note")) and pd.notna(survivor.get("Usage")):
            update["수량"] = survivor["Usage"]
        if _legacy_row_key(update) != _legacy_row_key(survivor):
            raise RuntimeError(f"Different job details at {stamp}")
        result = push_record_to_web_app(update, action="update", original_entry_time=stamp, web_app_url=web_app_url)
    if result.get("status") != "success":
        raise RuntimeError(result.get("message") or "Mobile replacement failed")
    actual = group(fetch_records_from_web_app(web_app_url)[1])
    if list(map(_legacy_row_key, actual)) != list(map(_legacy_row_key, local)):
        raise RuntimeError(f"Mobile replacement not confirmed: {stamp}")


def _flush_pending_deletes(inventory, web_app_url):
    path = inventory.with_name(".mobile_pending_deletes.json")
    pending = _load_pending_deletes(path)
    if not pending:
        return

    local_times = _inventory_entry_times(inventory)
    headers, cloud = fetch_records_from_web_app(web_app_url)
    if any(key.startswith("ID:") for key in pending) and "ClientRequestID" not in headers:
        raise ValueError("모바일 응답에 작업 ID 열이 없어 삭제 요청을 보관했습니다.")
    cloud_times = Counter(_deletion_keys(cloud))
    for entry_time in sorted(pending):
        if entry_time.startswith("ROW:"):
            _resolve_legacy_delete(inventory, entry_time, cloud, web_app_url)
        elif entry_time not in local_times and entry_time in cloud_times:
            if cloud_times[entry_time] != 1:
                raise RuntimeError(f"같은 입력 시각의 모바일 기록이 여러 건입니다: {entry_time}")
            if entry_time.startswith("ID:"):
                result = push_delete_to_web_app("", web_app_url=web_app_url, client_request_id=entry_time[3:])
            else:
                result = push_delete_to_web_app(entry_time, web_app_url=web_app_url)
            if result.get("status") != "success":
                raise RuntimeError(result.get("message") or result.get("detail") or "모바일 삭제 전송 실패")
        pending.remove(entry_time)
        _write_pending_deletes(path, pending)


def sync_all_central_sources() -> Dict[str, Any]:
    if not _CENTRAL_SYNC_LOCK.acquire(blocking=False):
        return {"status": "busy", "message": "모바일 동기화가 이미 진행 중입니다."}
    try:
        return _sync_all_central_sources()
    finally:
        _CENTRAL_SYNC_LOCK.release()


def _sync_all_central_sources() -> Dict[str, Any]:
    """
    중앙지사 전체 데이터 소스 (Google Apps Script Web App + Google Drive + Local) 자동 통합 동기화
    휴대폰에서 저장된 내역을 앱 실행 시 또는 백그라운드에서 자동으로 감지하여 엑셀에 반영합니다.
    """
    if is_development():
        return disabled_sync_result()
    total_added = 0
    pulled_count = 0
    pushed_count = 0
    updated_count = 0
    deleted_count = 0
    conflict_count = 0
    messages = []
    errors = []
    mobile_synced = False

    cfg = load_sync_config()
    target_url = cfg.get("web_app_url")
    try:
        inventories = list(dict.fromkeys(path.resolve() for path in get_all_inventory_paths()))
        _validate_pending_deletes_across_inventories(inventories)
        if target_url:
            for inventory in inventories:
                _flush_pending_deletes(inventory, target_url)
    except Exception as exc:
        return {"status": "error", "message": f"모바일 삭제 동기화 보류: {exc}"}

    # 1. Google Drive 및 Local 간 상호 동기화
    res_drive = sync_local_and_drive_files()
    if res_drive.get("status") != "success":
        errors.append(res_drive.get("message", "로컬/공유 드라이브 동기화 실패"))
    if res_drive.get("added_count", 0) > 0:
        total_added += res_drive["added_count"]
        messages.append(res_drive["message"])

    # 2. Google Apps Script 클라우드 Web App 동기화 (설정된 경우)
    if target_url:
        try:
            for p in inventories:
                res_web = run_sync(target_url, inventory_path=p)
                added = res_web.get("added_count", 0)
                total_added += added
                pulled_count += res_web.get("pulled_count", added)
                pushed_count += res_web.get("pushed_count", 0)
                updated_count += res_web.get('updated_count', 0)
                deleted_count += res_web.get('deleted_count', 0)
                conflict_count += res_web.get('conflict_count', 0)
                if res_web.get("status") == "success":
                    mobile_synced = True
                    if res_web.get("message"):
                        messages.append(res_web["message"])
                else:
                    errors.append(res_web.get("message", f"웹 앱 동기화 실패: {p}"))
        except Exception as e:
            errors.append(f"웹 앱 동기화 건너뜀: {e}")

    summary_parts = messages + errors
    summary_msg = " / ".join(summary_parts) if summary_parts else "이미 최신 상태입니다."
    return {
        "status": "error" if errors else "success",
        "added_count": total_added,
        "pulled_count": pulled_count,
        "pushed_count": pushed_count,
        "updated_count": updated_count,
        "deleted_count": deleted_count,
        "conflict_count": conflict_count,
        "errors": errors,
        "last_success_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S") if mobile_synced and not errors else "",
        "message": summary_msg
    }


_WORK_LOG_SIZE_LENGTH = {
    '1100A': 3.511,  '1000A': 3.1919, '900A': 2.8727, '850A': 2.7131,
    '800A':  2.5535, '750A':  2.3939, '700A': 2.2343, '650A': 2.0747,
    '600A':  1.9151, '550A':  1.7555, '500A': 1.5959, '450A': 1.4363,
    '400A':  1.2767, '350A':  1.1172, '300A': 1.0006, '250A': 0.8401,
    '200A':  0.6795, '150A':  0.519,  '125A': 0.4392, '100A': 0.3591,
    '80A':   0.2799, '65A':   0.2397, '50A':  0.1901, '40A':  0.1527,
    '32A':   0.1341, '25A':   0.1068, '20A':  0.0855,
}


def _classify_paut_material_key(pipe_num: int) -> str:
    if pipe_num >= 300:
        return "PAUT_300A 이상"
    if pipe_num == 250:
        return "PAUT_250A"
    if pipe_num == 200:
        return "PAUT_200A"
    if pipe_num >= 125:
        return "PAUT_150A-125A"
    return "PAUT_100A 이하"


def build_work_log_sync_records(date_str: str, day_data: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Convert a PC daily work log day entry into grouped billing/filter records for GAS WorkLogSync."""
    import re
    from .services.ndt_calculator import calculate_billing

    ndt_rows = (day_data or {}).get("ndt_results") or []
    if not ndt_rows:
        return []

    mat_costs: Dict[str, Any] = {}
    labor_costs: Dict[str, Any] = {}
    legacy_cfg = Path(__file__).resolve().parent / "config.json"
    cfg_file = resolve_runtime_config("config.json", legacy_cfg)
    if cfg_file.exists():
        try:
            cfg = json.loads(cfg_file.read_text(encoding="utf-8"))
            mat_costs = cfg.get("MATERIAL_COST") or {}
            labor_costs = cfg.get("LABOR_COST") or {}
        except (OSError, json.JSONDecodeError, AttributeError, TypeError) as error:
            logger.warning("Billing config could not be loaded (%s)", type(error).__name__)

    grouped: Dict[Tuple[str, str, str, str, str, str], Dict[str, Any]] = {}
    for row in ndt_rows:
        if not isinstance(row, dict):
            continue
        method = str(row.get("검사방법") or "").strip().upper()
        if method not in ("PAUT", "RT", "MT", "PT", "UT"):
            continue
        company = str(row.get("업체") or "").strip() or "한국지역난방공사"
        section = str(row.get("구간") or "").strip()
        line_no = str(row.get("라인번호") or "").strip()
        work_time = "야간" if "야간" in str(row.get("근무구분") or "") else "일반"
        spec_str = str(row.get("규격") or "").strip()

        pipe_match = re.search(r"(\d+)\s*A", line_no, re.IGNORECASE) or re.search(r"(\d+)\s*A", spec_str, re.IGNORECASE)
        pipe_num = int(pipe_match.group(1)) if pipe_match else 0
        pipe_key = f"{pipe_num}A" if pipe_num else ""

        if method == "RT":
            try:
                qty = float(str(row.get("RT_OR") or "0").replace(",", "") or 0)
            except ValueError:
                qty = 0.0
            unit = "매"
            mat_key = 'RT_3 1/3 x 6"' if "6" in spec_str else 'RT_3 1/3 x 12"'
        else:
            qty = 0.0
            work_cat = str(row.get("작업구분") or "").strip()
            if work_cat == "핫태핑":
                try:
                    from .hot_tapping import inspection_length
                    qty = float(inspection_length(row))
                except Exception:
                    qty = 0.0
            if qty <= 0 and pipe_key in _WORK_LOG_SIZE_LENGTH:
                qty = _WORK_LOG_SIZE_LENGTH[pipe_key]
            if qty <= 0:
                try:
                    qty = float(str(row.get("검사량") or "0").replace(",", "") or 0)
                except ValueError:
                    qty = 0.0
            unit = "M"
            if method == "PAUT":
                mat_key = _classify_paut_material_key(pipe_num or 300)
            elif method == "MT":
                mat_key = "MT_MT"
            elif method == "PT":
                mat_key = "PT_PT"
            else:
                mat_key = f"{method}_{pipe_key or 'STD'}"

        if qty <= 0 and not section and not line_no:
            continue

        key = (company, section, line_no, method, work_time, mat_key)
        bucket = grouped.get(key)
        if bucket is None:
            loc_parts = ["[열수송관] 중앙지사"]
            if section:
                loc_parts.append(section)
            if line_no:
                loc_parts.append(line_no)
            bucket = {
                "date": date_str,
                "company": company,
                "section": section,
                "line_no": line_no,
                "ndt_type": method,
                "work_time": work_time,
                "material_type": mat_key,
                "qty": 0.0,
                "unit": unit,
                "unit_price": 0,
                "subtotal": 0,
                "loc": " / ".join(loc_parts),
            }
            grouped[key] = bucket
        bucket["qty"] += qty

    results: List[Dict[str, Any]] = []
    for bucket in grouped.values():
        qty_val = round(bucket["qty"], 4)
        bucket["qty"] = qty_val
        if mat_costs and labor_costs and bucket["ndt_type"] in ("PAUT", "RT", "MT", "PT"):
            try:
                calc = calculate_billing(
                    quantity=qty_val,
                    adjusted_quantity=qty_val,
                    material_key=bucket["material_type"],
                    ndt_type=bucket["ndt_type"],
                    location="열배관",
                    work_time=bucket["work_time"],
                    material_costs=mat_costs,
                    labor_costs=labor_costs,
                    overhead_rate=1.1,
                    technical_fee_rate=0.2,
                )
                bucket["unit_price"] = int(calc.get("unit_price") or 0)
                bucket["subtotal"] = int(calc.get("supply_amount") or round(qty_val * bucket["unit_price"]))
            except Exception:
                pass
        results.append(bucket)
    return results


def push_work_log_to_web_app(
    date_str: str,
    day_data: Dict[str, Any],
    web_app_url: Optional[str] = None,
) -> Dict[str, Any]:
    """Push a PC daily work log day (section/line_no/qty/billing) to GAS WorkLogSync."""
    if is_development():
        return disabled_sync_result()
    url = (web_app_url or "").strip()
    if not url:
        url = str(load_sync_config().get("web_app_url") or "").strip()
    if not url:
        return {"status": "skipped", "message": "Google 웹 앱 URL이 설정되지 않았습니다."}

    records = build_work_log_sync_records(date_str, day_data)
    payload = json.dumps(
        {"action": "sync_work_log", "date": date_str, "records": records},
        ensure_ascii=False,
    ).encode("utf-8")
    req = urllib.request.Request(
        url,
        data=payload,
        headers={
            "Content-Type": "application/json; charset=utf-8",
            "User-Agent": "Central-Office-PC/1.0",
        },
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=40) as resp:
        raw = resp.read().decode("utf-8", errors="replace")
    try:
        return json.loads(raw)
    except ValueError:
        return {"status": "ok", "raw": raw[:200]}


def push_work_log_async(date_str: str, day_data: Dict[str, Any]) -> None:
    """Fire-and-forget background push of PC work log to mobile GAS WorkLogSync."""
    if is_development():
        return
    from threading import Thread
    from copy import deepcopy

    snapshot = deepcopy(day_data)

    def _worker():
        try:
            push_work_log_to_web_app(date_str, snapshot)
        except Exception as exc:
            logger.debug("WorkLogSync background push skipped/failed: %s", exc)

    Thread(target=_worker, daemon=True).start()


if __name__ == "__main__":
    import sys
    url = sys.argv[1] if len(sys.argv) > 1 else None
    result = run_sync(url) if url else sync_all_central_sources()
    print(json.dumps(result, ensure_ascii=False, indent=2))

