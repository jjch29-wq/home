"""Preview and verify local Central work-log backups without changing the source."""
import json
from datetime import date
from pathlib import Path

from site_apps.central.src.rt_quantities import corrected_rt_history


def backup_paths(path):
    base = str(path) + '.backup.json'
    return [Path(base + (f'.{i}' if i else '')) for i in range(5)]


def decode_history(raw):
    def unique(entries):
        result = {}
        for key, value in entries:
            if key in result:
                raise ValueError(f'중복 항목 {key}')
            result[key] = value
        return result

    data = json.loads(raw.decode('utf-8-sig'), object_pairs_hook=unique)
    if not isinstance(data, dict) or not data:
        raise ValueError('비어 있거나 작업일보 형식이 아닙니다.')
    for day, entry in data.items():
        if date.fromisoformat(day).isoformat() != day or not isinstance(entry, dict):
            raise ValueError(f'{day} 일보 형식 오류')
        if not set(entry).intersection(('weather', 'remarks', 'qty_data', 'ndt_results',
                                         'process_photos', 'equip_data', 'personnel_data')):
            raise ValueError(f'{day} 작업일보 항목이 없습니다.')
        for key in ('qty_data', 'equip_data', 'personnel_data'):
            values = entry.get(key, {})
            if not isinstance(values, dict) or (key != 'personnel_data' and
                    not all(isinstance(v, dict) for v in values.values())):
                raise ValueError(f'{day} {key} 형식 오류')
        for key in ('ndt_results', 'process_photos'):
            rows = entry.get(key, [])
            if not isinstance(rows, list) or not all(isinstance(r, dict) for r in rows):
                raise ValueError(f'{day} {key} 형식 오류')
    json.dumps(data, allow_nan=False)
    corrected_rt_history(data)
    return data


def current_bytes(path):
    try:
        return Path(path).read_bytes()
    except FileNotFoundError:
        return None


def describe_changes(original, restored):
    if original is None:
        return ['현재 작업일보 파일이 없습니다. 백업으로 새로 만듭니다.']
    try:
        current = decode_history(original)
    except (TypeError, ValueError, AttributeError):
        return ['현재 이력을 읽을 수 없어 날짜별 비교가 불가능합니다. 복원하면 현재 파일 전체가 교체됩니다.']
    return [f"{day}   {'추가' if day not in current else '삭제' if day not in restored else '변경'}"
            for day in sorted(current.keys() | restored.keys(), reverse=True)
            if current.get(day) != restored.get(day)]


def restore_selected(editor, path, selected, original):
    if path not in backup_paths(editor.history_path) or path.read_bytes() != selected:
        raise ValueError('백업이 바뀌었습니다. 다시 조회해 주세요.')
    history = decode_history(selected)
    editor._commit_active_cell_editor()
    if editor._capture_log_input() != editor._log_baseline:
        raise ValueError('미저장 입력이 있습니다. 작업일보를 저장한 후 다시 시도하세요.')
    live = Path(editor.history_path)
    version = live.stat().st_mtime if live.exists() else None
    if current_bytes(live) != original:
        raise ValueError('미리보기 이후 작업일보가 변경되었습니다. 다시 조회해 주세요.')
    editor.save_history(history, restore_version=(version, original))
