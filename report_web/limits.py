"""Bounded sliding windows for the single-worker report service."""

import logging
import math
import time
from collections import OrderedDict, deque
from threading import Lock

from fastapi import HTTPException

logger = logging.getLogger("uvicorn.error.report_web.limits")


class RequestLimits:
    # Separate buckets so uploads cannot exhaust a user's polling allowance.
    budgets = {"anonymous": 120, "invalid": 10, "read": 300, "write": 30, "email": 10}

    def __init__(self) -> None:
        self._lock = Lock()
        self._windows = {group: OrderedDict() for group in self.budgets}

    def check(self, group: str, identity: str, *, record: bool = True) -> None:
        with self._lock:
            now = time.monotonic()
            windows = self._windows[group]
            if identity not in windows:
                if not record:
                    return
                if len(windows) >= 4096:
                    windows.popitem(last=False)
                windows[identity] = deque()
            events = windows[identity]
            windows.move_to_end(identity)
            while events and now - events[0] >= 60:
                events.popleft()
            if len(events) >= self.budgets[group]:
                wait = max(1, math.ceil(60 - (now - events[0])))
                raise HTTPException(
                    429,
                    "Too many requests. Please retry later.",
                    headers={"Retry-After": str(wait)},
                )
            if record:
                events.append(now)
                if len(events) == self.budgets[group]:
                    logger.warning("Request limit reached: group=%s identity=%s", group, identity)
