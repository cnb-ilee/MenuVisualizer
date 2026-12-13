"""
core/cleanup.py
===============
Utility to clean up old uploaded import files and generated export files
that are older than a specified threshold (default: 30 days / 1 month).

Automatically registered with Python's `atexit` module to purge stale
files whenever the application terminates.
"""

from __future__ import annotations

import atexit
import os
import time
from typing import Sequence


# 30 days in seconds: 30 days * 24 hours * 60 minutes * 60 seconds = 2,592,000s
ONE_MONTH_SECONDS: int = 30 * 24 * 60 * 60


def cleanup_old_files(
    directories: Sequence[str] | None = None,
    max_age_seconds: int = ONE_MONTH_SECONDS,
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
        Maximum file age in seconds before deletion. Defaults to 30 days (1 month).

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
    max_age_seconds: int = ONE_MONTH_SECONDS,
) -> None:
    """
    Register the cleanup handler with Python's `atexit` so that stale import
    and export files are automatically pruned whenever the process terminates.
    """
    atexit.register(cleanup_old_files, directories=directories, max_age_seconds=max_age_seconds)
