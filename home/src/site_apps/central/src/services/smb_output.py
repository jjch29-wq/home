"""Publish completed workbooks without replacing an existing statement."""
import os
from pathlib import Path
from tempfile import NamedTemporaryFile


def save_new_workbook(workbook, destination):
    target = Path(destination)
    with NamedTemporaryFile(dir=target.parent, suffix=".xlsx", delete=False) as stream:
        temp = Path(stream.name)
    try:
        workbook.save(temp)
        try:
            if os.name == "nt":
                # Windows rename fails if the destination already exists.
                os.rename(temp, target)
            else:
                os.link(temp, target)
        except FileExistsError as exc:
            raise FileExistsError("같은 이름의 파일이 있습니다. 다른 이름으로 저장하세요.") from exc
    finally:
        temp.unlink(missing_ok=True)
