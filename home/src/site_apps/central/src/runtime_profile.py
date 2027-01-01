"""Local development isolation; production worktrees keep their existing paths."""
import os
import sys
from pathlib import Path


def is_personal_build():
    """Return whether the isolated, per-Windows-user executable is running."""
    return bool(getattr(sys, "central_personal_build", False))


def personal_data_root():
    """Keep trial/personal build data away from source and production storage."""
    local_app_data = os.environ.get("LOCALAPPDATA", "").strip()
    base = Path(local_app_data) if local_app_data else Path.home() / "AppData" / "Local"
    return base / "CentralPersonal"


def sync_disabled():
    return is_personal_build() or is_development()


def is_development():
    if is_personal_build():
        return True
    explicit = os.environ.get("PMI_CENTRAL_DEVELOPMENT", "").strip().lower()
    if explicit in {"1", "true", "yes", "on"}:
        return True
    root = Path(__file__).resolve().parents[5]
    if (root / '.central-development-mode').exists():
        return True
    git_path = root / '.git'
    if git_path.is_file():
        pointer = git_path.read_text(encoding='utf-8').strip()
        if not pointer.startswith('gitdir: '):
            return False
        git_path = (root / pointer[8:]).resolve()
    head = git_path / 'HEAD'
    try:
        return head.exists() and head.read_text(encoding='utf-8').strip() == 'ref: refs/heads/중앙지사-개발'
    except OSError:
        return False


def disabled_sync_result():
    return {'status': 'success', 'added_count': 0, 'pulled_count': 0,
            'pushed_count': 0, 'disabled': True,
            'message': '개발용: 운영 클라우드 동기화가 차단되어 있습니다.'}
