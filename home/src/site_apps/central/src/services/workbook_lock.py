"""Short-lived writer exclusion on a shared filesystem, independent of app leases."""
from contextlib import contextmanager
import os
from pathlib import Path


@contextmanager
def workbook_writer(target):
    target = Path(target).resolve()
    target.parent.mkdir(parents=True, exist_ok=True)
    # Keep the sidecar in place. Unlinking it could split writers across two locks.
    marker = target.with_name(f".{target.name}.writer.lock")
    with marker.open("a+b") as stream:
        stream.seek(0)
        try:
            if os.name == "nt":
                import msvcrt
                msvcrt.locking(stream.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl
                fcntl.flock(stream, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError as exc:
            raise RuntimeError(
                f"{target.name} 저장 잠금을 얻지 못했습니다. 다른 창의 저장·복원이 끝난 뒤 "
                "입력 내용을 보존하고 최신 자료를 다시 불러와 주세요."
            ) from exc
        # Closing the handle also releases the lock on process termination.
        yield
