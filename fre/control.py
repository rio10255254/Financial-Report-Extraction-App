"""暫停／停止控制。所有耗時步驟都會經過 checkpoint()，因此按下後立即生效。"""

from __future__ import annotations

import threading
import time

from .models import Cancelled


class Control:
    def __init__(self) -> None:
        self._resume = threading.Event()
        self._resume.set()
        self._stop = threading.Event()

    @property
    def paused(self) -> bool:
        return not self._resume.is_set()

    @property
    def stopped(self) -> bool:
        return self._stop.is_set()

    def pause(self) -> None:
        if not self.stopped:
            self._resume.clear()

    def resume(self) -> None:
        self._resume.set()

    def stop(self) -> None:
        self._stop.set()
        self._resume.set()  # 暫停中也要能停止

    def checkpoint(self) -> None:
        self._resume.wait()
        if self.stopped:
            raise Cancelled

    def sleep(self, seconds: float) -> None:
        """可被停止中斷的等待。"""
        deadline = time.monotonic() + seconds
        while (left := deadline - time.monotonic()) > 0:
            if self._stop.wait(left):
                break
        self.checkpoint()
