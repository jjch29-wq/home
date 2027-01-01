"""Local evidence for switching PCs. Drive can deliver the two files out of order."""
import json
import logging
import os
import platform
import tempfile
from datetime import datetime
from pathlib import Path

import pandas as pd


def save_origin(path, digest):
    target = Path(path).with_suffix('.origin.json')
    temp = None
    try:
        with tempfile.NamedTemporaryFile('w', encoding='utf-8', dir=target.parent,
                                         delete=False, suffix='.tmp') as stream:
            temp = Path(stream.name)
            json.dump(dict(pc=platform.node(), saved=datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                           digest=digest), stream)
        os.replace(temp, target)
    except OSError:
        logging.warning('Central inventory origin could not be recorded', exc_info=True)
    finally:
        if temp:
            try:
                temp.unlink(missing_ok=True)
            except OSError:
                logging.warning('Central origin temporary file still present')


def describe(app):
    path = os.path.abspath(app.db_path)
    source, digest = getattr(app, '_inventory_version', (None, None))
    if getattr(app, '_inventory_load_failed', False) or source != path or not digest or not os.path.isfile(path):
        return '재고 불러오기 상태 확인 필요'
    origin = '저장 PC 기록 없음'
    try:
        info = json.loads(Path(path).with_suffix('.origin.json').read_text(encoding='utf-8'))
        if isinstance(info, dict) and info.get('digest') == digest and info.get('pc') and info.get('saved'):
            origin = f"저장 PC {info['pc']} · {info['saved']}"
        else:
            origin = '저장 기록 불일치 · Drive 동기화 확인 필요'
    except FileNotFoundError:
        pass
    except (ValueError, OSError):
        origin = '저장 PC 기록 읽기 실패'
    frame = getattr(app, 'daily_usage_df', None)
    work = '작업 기록 없음'
    if frame is not None and not frame.empty and 'Date' in frame:
        dates = pd.to_datetime(frame['Date'].astype(str).str[:10], errors='coerce')
        latest = dates.max()
        work = '작업일 확인 필요'
        if pd.notna(latest):
            rows = frame.loc[dates == latest]
            sites = rows['Site'].dropna().astype(str).str.strip() if 'Site' in rows else []
            labels = list(dict.fromkeys(s for s in sites if s and s != 'nan'))
            work = f"최근 작업일 {latest:%Y-%m-%d} · " + (' / '.join(labels) or '현장 미기재')
    return f'현재 PC 기준 · {work}    |    {origin}    |    다른 PC 동기화 미확인'
