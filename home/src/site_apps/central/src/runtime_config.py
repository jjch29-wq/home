"""Bootstrap local runtime configuration without shipping user settings."""
import json
import os
import shutil
import tempfile
from pathlib import Path


def ensure_initial_config(path):
    """Create an empty valid JSON config once; never replace an existing file."""
    target = Path(path)
    if target.exists():
        return False
    target.parent.mkdir(parents=True, exist_ok=True)
    created = False
    try:
        with target.open('x', encoding='utf-8') as stream:
            created = True
            json.dump({}, stream, ensure_ascii=False, indent=2)
            stream.write('\n')
            stream.flush()
            os.fsync(stream.fileno())
    except FileExistsError:
        return False
    except Exception:
        if created:
            try:
                target.unlink()
            except OSError:
                pass
        raise
    return True


def resolve_runtime_config(filename, legacy_path=None):
    """Return a mutable config path outside source, copying a legacy file once."""
    from .data_sync import get_business_data_dir

    target = Path(get_business_data_dir()) / filename
    legacy = Path(legacy_path) if legacy_path else None
    if target.exists() or legacy is None or not legacy.is_file():
        return target
    if target.resolve() == legacy.resolve():
        return target

    target.parent.mkdir(parents=True, exist_ok=True)
    temp_path = None
    try:
        with tempfile.NamedTemporaryFile(
            prefix=f".{target.name}.", suffix=".tmp", dir=target.parent, delete=False
        ) as stream:
            temp_path = Path(stream.name)
        shutil.copy2(legacy, temp_path)
        try:
            os.link(temp_path, target)
        except FileExistsError:
            pass
    finally:
        if temp_path and temp_path.exists():
            temp_path.unlink()
    return target
