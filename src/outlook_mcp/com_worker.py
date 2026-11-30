"""Single-thread STA COM executor for safe win32com calls."""

from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor
from typing import Callable, TypeVar

T = TypeVar("T")


class ComWorker:
    """Executes COM operations on a single dedicated worker thread."""

    def __init__(self) -> None:
        self._executor = ThreadPoolExecutor(
            max_workers=1,
            thread_name_prefix="outlook-com",
        )

    def run(self, fn: Callable[..., T], *args: object, **kwargs: object) -> T:
        """Run a callable on the dedicated COM thread with CoInitialize."""

        def _wrapped() -> T:
            try:
                import pythoncom  # type: ignore[import-untyped]
            except ImportError:
                return fn(*args, **kwargs)

            pythoncom.CoInitialize()
            try:
                return fn(*args, **kwargs)
            finally:
                pythoncom.CoUninitialize()

        return self._executor.submit(_wrapped).result()

    def close(self) -> None:
        """Shut down the underlying worker thread."""
        self._executor.shutdown(wait=False)
