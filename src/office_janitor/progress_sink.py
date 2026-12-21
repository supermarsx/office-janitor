"""!
@brief Route progress to the active UI without redirecting process-wide stdout.
"""

from __future__ import annotations

from collections.abc import Callable, Iterator
from contextlib import contextmanager
from contextvars import ContextVar

_sink: ContextVar[Callable[[str], None] | None] = ContextVar("progress_sink", default=None)


def has_sink() -> bool:
    """Return whether this execution context owns a UI progress sink."""
    return _sink.get() is not None


def emit(message: str) -> bool:
    """Deliver progress when a UI sink is active."""
    sink = _sink.get()
    if sink is None:
        return False
    sink(message)
    return True


@contextmanager
def route_to(sink: Callable[[str], None]) -> Iterator[None]:
    """Route progress for a single execution; restore the prior sink on exit."""
    token = _sink.set(sink)
    try:
        yield
    finally:
        _sink.reset(token)
