"""Writing files without harming the old one, plain words for file errors, and copies kept for a crash."""

from __future__ import annotations

from contextlib import contextmanager
from dataclasses import dataclass
import json
import os
from pathlib import Path
import re
import shutil
import time
from typing import Iterator
import uuid

from hms_office.common.i18n import tr


@contextmanager
def atomic_path(path: str | Path) -> Iterator[Path]:
    """Give a name next to ``path`` to write to; it becomes ``path`` only when everything was written."""
    target = Path(path)
    if target.exists() and not os.access(target, os.W_OK):
        raise PermissionError(13, "read-only file", str(target))
    tmp = target.with_name(f".~{uuid.uuid4().hex[:8]}{target.suffix}")
    try:
        yield tmp
        os.replace(tmp, target)
    finally:
        tmp.unlink(missing_ok=True)


def write_text_file(path: str | Path, text: str, encoding: str = "utf-8") -> None:
    with atomic_path(path) as tmp:
        tmp.write_text(text, encoding=encoding)


class UserFileError(ValueError):
    """Its text is written for the user and says all there is to say."""


def explain_file_error(exc: BaseException, lang: str | None = None) -> str:
    """What went wrong, in words an office worker can act on. Errors of the Rust cores arrive as text."""
    if isinstance(exc, UserFileError):
        return str(exc)
    found = re.search(r"os error (\d+)", str(exc))
    code = getattr(exc, "winerror", None) or (int(found.group(1)) if found else 0)
    if isinstance(exc, PermissionError) or code in (5, 19, 32, 33):
        return tr(
            "Tệp đang mở trong chương trình khác, là tệp chỉ đọc, hoặc bạn không có quyền ghi vào thư mục này.",
            "The file is open in another program or read-only, or you may not write to this folder.",
            "파일이 다른 프로그램에서 열려 있거나 읽기 전용이거나 이 폴더에 쓸 권한이 없습니다.",
            lang=lang,
        )
    if code in (39, 112) or getattr(exc, "errno", None) == 28:
        return tr("Ổ đĩa đã đầy.", "The disk is full.", "디스크가 가득 찼습니다.", lang=lang)
    if isinstance(exc, FileNotFoundError) or code in (2, 3, 53, 67):
        return tr(
            "Không tìm thấy tệp hoặc thư mục; ổ đĩa hay máy chủ có thể đã ngắt kết nối.",
            "The file or folder was not found; the drive or server may be disconnected.",
            "파일이나 폴더를 찾을 수 없습니다. 드라이브나 서버 연결이 끊겼을 수 있습니다.",
            lang=lang,
        )
    return tr(
        f"Tệp có thể đã hỏng hoặc không đúng định dạng.\n({str(exc)[:200]})",
        f"The file may be damaged or of another type.\n({str(exc)[:200]})",
        f"파일이 손상되었거나 형식이 다를 수 있습니다.\n({str(exc)[:200]})",
        lang=lang,
    )


@dataclass(frozen=True, slots=True)
class RecoveryCopy:
    folder: Path
    file: Path
    source: str  # the document it was made from, or "" for one never saved
    title: str
    saved_at: float


class RecoveryStore:
    """Copies of unsaved work of one window. Those of windows that did not end properly can be found again.

    A running window keeps ``running`` open, which Windows does not let anyone delete: whoever can delete it
    knows that the window is gone, also after its process number was given to another program.
    """

    def __init__(self, root: Path) -> None:
        self._root = root
        self._folder: Path | None = None
        self._running = None

    def folder(self) -> Path:
        if self._folder is None:
            folder = self._root / uuid.uuid4().hex[:12]
            folder.mkdir(parents=True)
            self._running = open(folder / "running", "w")  # noqa: SIM115 - open as long as the window lives
            self._folder = folder
        return self._folder

    def commit(self, tmp: Path, name: str, source: Path | None, title: str) -> Path:
        """Make the freshly written ``tmp`` the only copy; the one before stays until this moment."""
        folder = self.folder()
        final = folder / name
        os.replace(tmp, final)
        meta = {"file": name, "source": str(source or ""), "title": title, "saved_at": time.time()}
        write_text_file(folder / "copy.json", json.dumps(meta, ensure_ascii=False))
        for old in folder.iterdir():
            if old.name not in (name, "copy.json", "running"):
                old.unlink(missing_ok=True)
        return final

    def clear(self) -> None:
        """The work is saved or given up."""
        if self._running is not None:
            self._running.close()
            self._running = None
        if self._folder is not None:
            shutil.rmtree(self._folder, ignore_errors=True)
            self._folder = None

    def orphans(self) -> list[RecoveryCopy]:
        found: list[RecoveryCopy] = []
        for folder in self._root.iterdir() if self._root.is_dir() else ():
            if not folder.is_dir() or folder == self._folder:
                continue
            try:
                (folder / "running").unlink(missing_ok=True)
            except OSError:
                continue  # its window is still open
            try:
                meta = json.loads((folder / "copy.json").read_text(encoding="utf-8"))
                file = folder / Path(str(meta["file"])).name
                if not file.is_file():
                    raise ValueError(file)
                found.append(RecoveryCopy(folder, file, str(meta["source"]), str(meta["title"]), float(meta["saved_at"])))
            except (FileNotFoundError, ValueError, KeyError, TypeError):
                shutil.rmtree(folder, ignore_errors=True)
            except OSError:  # something holds the file, such as a virus scanner: the copy is offered next time
                continue
        return sorted(found, key=lambda c: -c.saved_at)

    @staticmethod
    def forget(copy: RecoveryCopy) -> None:
        shutil.rmtree(copy.folder, ignore_errors=True)
