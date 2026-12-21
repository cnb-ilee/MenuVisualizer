"""
core/cleanup.py
===============
Utility to clean up old uploaded import files and generated export files
that are older than a threshold (default: 7 days).

Every upload and export writes a new timestamped file into imports/ or exports/,
so the app clears old ones both when it starts and when it exits
(`start_cleanup`). Starting matters because a forced close (Task Manager, a
crash, the live-mode launcher restarting the app) skips Python's `atexit`.

How long to keep files, in days, in order of precedence:
  1. the `--keep-days` command-line option,
  2. the MENU_VISUALIZER_KEEP_DAYS environment variable,
  3. DEFAULT_KEEP_DAYS (7).
"""

from __future__ import annotations

import atexit
import os
import time
from typing import Sequence

DAY_SECONDS: int = 24 * 60 * 60

# Default retention for files in imports/ and exports/.
DEFAULT_KEEP_DAYS: float = 7
DEFAULT_MAX_AGE_SECONDS: int = int(DEFAULT_KEEP_DAYS * DAY_SECONDS)

# Kept for callers that still pass a one-month threshold explicitly.
ONE_MONTH_SECONDS: int = 30 * DAY_SECONDS

KEEP_DAYS_ENV = "MENU_VISUALIZER_KEEP_DAYS"


def keep_days_from_env(default: float = DEFAULT_KEEP_DAYS) -> float:
    """Return the retention in days from MENU_VISUALIZER_KEEP_DAYS, or `default`."""
    raw = os.environ.get(KEEP_DAYS_ENV, "").strip()
    if not raw:
        return default
    try:
        days = float(raw)
    except ValueError:
        return default
    return days if days >= 0 else default


def cleanup_old_files(
    directories: Sequence[str] | None = None,
    max_age_seconds: int = DEFAULT_MAX_AGE_SECONDS,
) -> list[str]:
    """
    Remove files in the specified directories whose modification time (mtime)
    is older than `max_age_seconds`.

    Parameters
    ----------
    directories : Sequence[str] | None, optional
        List of directory paths to clean (e.g. ['imports', 'exports']).
        If None, resolves 'imports' and 'exports' relative to project root.
    max_age_seconds : int, optional
        Maximum file age in seconds before deletion. Defaults to 7 days.

    Returns
    -------
    list[str]
        List of absolute file paths that were deleted.
    """
    if directories is None:
        base_dir = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", ".."))
        directories = [
            os.path.join(base_dir, "imports"),
            os.path.join(base_dir, "exports"),
        ]

    deleted_files: list[str] = []
    now = time.time()
    cutoff_time = now - max_age_seconds

    for directory in directories:
        if not os.path.exists(directory) or not os.path.isdir(directory):
            continue

        for entry in os.listdir(directory):
            file_path = os.path.join(directory, entry)
            # Only remove regular files, do not touch subdirectories
            if not os.path.isfile(file_path):
                continue

            try:
                mtime = os.path.getmtime(file_path)
                if mtime < cutoff_time:
                    os.remove(file_path)
                    deleted_files.append(file_path)
            except OSError:
                # File may be locked by another process or permissions restricted
                pass

    return deleted_files


def register_exit_cleanup(
    directories: Sequence[str] | None = None,
    max_age_seconds: int = DEFAULT_MAX_AGE_SECONDS,
) -> None:
    """
    Register the cleanup handler with Python's `atexit` so that stale import
    and export files are automatically pruned whenever the process terminates.
    """
    atexit.register(cleanup_old_files, directories=directories, max_age_seconds=max_age_seconds)


def start_cleanup(
    directories: Sequence[str],
    keep_days: float | None = None,
) -> list[str]:
    """
    Clear files older than `keep_days` now (at launch) and again at exit.

    `keep_days` of None uses MENU_VISUALIZER_KEEP_DAYS or DEFAULT_KEEP_DAYS.
    Returns the files deleted now.
    """
    days = keep_days_from_env() if keep_days is None else keep_days
    max_age = int(max(days, 0) * DAY_SECONDS)
    deleted = cleanup_old_files(directories=directories, max_age_seconds=max_age)
    register_exit_cleanup(directories=directories, max_age_seconds=max_age)
    return deleted
