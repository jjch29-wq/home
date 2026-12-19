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


def replace_runtime_file(temporary, destination):
    """Replace a runtime file, including on drives without atomic rename support.

    Local filesystems keep the normal atomic ``os.replace`` path.  Some virtual
    and network drives on Windows reject that operation with WinError 1 even
    when both files share a directory.  For that specific limitation, retain
    the previous bytes for rollback and copy the already-complete temporary
    file into place.
    """
    source = Path(temporary)
    target = Path(destination)
    try:
        os.replace(source, target)
        return
    except OSError as error:
        if getattr(error, "winerror", None) != 1:
            raise

    previous = target.read_bytes() if target.exists() else None
    try:
        with source.open("rb") as input_stream, target.open("wb") as output_stream:
            shutil.copyfileobj(input_stream, output_stream)
            output_stream.flush()
    except Exception:
        try:
            if previous is None:
                target.unlink(missing_ok=True)
            else:
                with target.open("wb") as output_stream:
                    output_stream.write(previous)
                    output_stream.flush()
        except OSError:
            pass
        raise
    else:
        source.unlink(missing_ok=True)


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
        except OSError as error:
            if getattr(error, "winerror", None) != 1:
                raise
            # Google Drive and some virtual drives do not support hard links.
            # Exclusive creation preserves the original no-overwrite contract
            # if another app instance creates the runtime config first.
            try:
                with temp_path.open("rb") as input_stream, target.open("xb") as output_stream:
                    shutil.copyfileobj(input_stream, output_stream)
                    output_stream.flush()
            except FileExistsError:
                pass
    finally:
        if temp_path and temp_path.exists():
            temp_path.unlink()
    return target
