"""Background task runner so LibreOffice and PDF rendering never block the UI."""

from __future__ import annotations

import logging
import threading
from typing import Any, Callable

from PySide6.QtCore import QObject, Signal, Slot

log = logging.getLogger(__name__)


class TaskWorker(QObject):
    """Runs ``fn(worker)`` on a ``QThread``.

    The function can call :meth:`report` and :meth:`emit_item` and should poll
    :attr:`cancel_event`. Signals are delivered to receivers in the GUI thread
    (queued connections), so slots must be methods of GUI-thread QObjects.
    """

    progress = Signal(int, str)
    item = Signal(object)
    succeeded = Signal(object)
    failed = Signal(object)
    finished = Signal()

    def __init__(self, kind: str, fn: Callable[["TaskWorker"], Any]) -> None:
        super().__init__()
        self.kind = kind
        self._fn = fn
        self.cancel_event = threading.Event()

    def report(self, percent: int, message: str) -> None:
        self.progress.emit(max(0, min(100, int(percent))), message)

    def emit_item(self, value: object) -> None:
        self.item.emit(value)

    def cancel(self) -> None:
        self.cancel_event.set()

    @Slot()
    def run(self) -> None:
        try:
            result = self._fn(self)
        except BaseException as exc:  # report everything; the thread must not die silently
            log.log(logging.INFO if self.cancel_event.is_set() else logging.ERROR,
                    "Task %r failed", self.kind, exc_info=True)
            self.failed.emit(exc)
        else:
            self.succeeded.emit(result)
        finally:
            self.finished.emit()
