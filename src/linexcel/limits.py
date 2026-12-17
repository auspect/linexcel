"""Validation and warnings shared by the public Python functions."""

import sys
import warnings
from typing import TYPE_CHECKING


def validate_limits(**limits: int | None) -> None:
    """None selects a default; zero is a real limit, never 'unlimited'."""
    for name, value in limits.items():
        if value is None:
            continue
        if isinstance(value, bool) or not isinstance(value, int):
            raise TypeError(f"{name} must be a non-negative integer or None")
        if value < 0:
            raise ValueError(f"{name} must be a non-negative integer or None")


def warn_caller(message: str, category: type[Warning]) -> None:
    """Warn at the line that called linexcel, however deep this is noticed."""
    level, frame = 1, sys._getframe(0)
    while frame and frame.f_globals.get("__name__", "").partition(".")[0] == "linexcel":
        level, frame = level + 1, frame.f_back
    warnings.warn(message, category, stacklevel=level)


if not TYPE_CHECKING:  # A type checker still refuses the names that are gone.

    def __getattr__(name):
        from linexcel._removed import find

        return find(__name__, name)
