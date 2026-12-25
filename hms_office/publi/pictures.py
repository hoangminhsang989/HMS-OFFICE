"""Pictures of a publication: decoded once, not for every letter typed."""

from __future__ import annotations

import base64
from collections import OrderedDict
from pathlib import PurePath

from PySide6.QtCore import QBuffer, QByteArray, QIODevice, QSize, Qt
from PySide6.QtGui import QImage, QImageIOHandler, QImageReader

_SCREEN_PX = 2000  # longer side of the copy for the screen and the small page pictures
_CACHE_BYTES = 300_000_000
_READ_LIMIT_MB = 1024  # that of Qt is 256, too little for a poster of 80 megapixels

_small: OrderedDict[str, tuple[QImage, bool]] = OrderedDict()  # data -> (copy, it is the full size)
_last_full: tuple[str, QImage] = ("", QImage())


def _read(data: bytes, *, upright: bool = False) -> tuple[QImage, bool]:
    """The picture, and whether the camera had stored it turned."""
    if 0 < QImageReader.allocationLimit() < _READ_LIMIT_MB:
        QImageReader.setAllocationLimit(_READ_LIMIT_MB)
    buffer = QBuffer()
    buffer.setData(QByteArray(data))
    buffer.open(QIODevice.OpenModeFlag.ReadOnly)
    reader = QImageReader(buffer)
    reader.setDecideFormatFromContent(True)
    reader.setAutoTransform(upright)
    turned = reader.transformation() != QImageIOHandler.Transformation.TransformationNone
    return reader.read(), turned


def picture(b64: str, need_w: float = 0.0, need_h: float = 0.0) -> QImage:
    """The picture with at least so many pixels, if it has them. Null if it cannot be shown."""
    global _last_full
    if b64 in _small:
        _small.move_to_end(b64)
        copy, is_full = _small[b64]
        if is_full or (copy.width() >= need_w and copy.height() >= need_h):
            return copy
    if _last_full[0] == b64:
        return _last_full[1]
    try:
        full = _read(base64.b64decode(b64))[0]
    except ValueError:
        full = QImage()
    if b64 not in _small:
        is_full = max(full.width(), full.height()) <= _SCREEN_PX
        copy = full if is_full else full.scaled(_SCREEN_PX, _SCREEN_PX, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
        _small[b64] = (copy, is_full)
        while len(_small) > 1 and sum(im.sizeInBytes() for im, _f in _small.values()) > _CACHE_BYTES:
            _small.popitem(last=False)
        if is_full or (copy.width() >= need_w and copy.height() >= need_h):
            return copy
    _last_full = (b64, full)
    return full


def prepare(data: bytes, name: str) -> tuple[bytes, QSize] | None:
    """A picture file ready to be put into a publication, standing upright. None if it is not a picture."""
    im, turned = _read(data, upright=True)
    if im.isNull():
        return None
    if turned:  # nothing that shows the page later looks at the mark of the camera
        out = QByteArray()
        buffer = QBuffer(out)
        buffer.open(QIODevice.OpenModeFlag.WriteOnly)
        im.save(buffer, "PNG" if name.lower().endswith(".png") else "JPEG", 95)
        data = out.data()
    return data, im.size()


def store(media: dict[str, str], name: str, data: bytes) -> str:
    """Put a picture in and return its name; another picture of that name stays what it is."""
    b64 = base64.b64encode(data).decode("ascii")
    path, free, n = PurePath(name), name, 2
    while media.get(free, b64) != b64:
        free, n = f"{path.stem} ({n}){path.suffix}", n + 1
    media[free] = b64
    return free
