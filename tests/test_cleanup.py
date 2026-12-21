"""
tests/test_cleanup.py
=====================
Unit tests for core/cleanup.py: purging old import and export files (default 7 days),
at launch and at exit, with the retention configurable.
"""

import os
import shutil
import sys
import tempfile
import time
import unittest

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "src")))

from menu_visualizer.core.cleanup import (
    cleanup_old_files,
    register_exit_cleanup,
    start_cleanup,
    keep_days_from_env,
    ONE_MONTH_SECONDS,
    DAY_SECONDS,
    DEFAULT_KEEP_DAYS,
    KEEP_DAYS_ENV,
)


class TestCleanupOldFiles(unittest.TestCase):
    def setUp(self):
        self.test_dir = tempfile.mkdtemp(prefix="menu_visualizer_cleanup_test_")

    def tearDown(self):
        if os.path.exists(self.test_dir):
            shutil.rmtree(self.test_dir)

    def test_cleanup_deletes_files_older_than_one_month(self):
        old_file = os.path.join(self.test_dir, "old_export.xlsx")
        with open(old_file, "w") as f:
            f.write("old data")

        # Set mtime to 35 days ago (older than 30 days)
        past_time = time.time() - (35 * 24 * 60 * 60)
        os.utime(old_file, (past_time, past_time))

        deleted = cleanup_old_files(directories=[self.test_dir], max_age_seconds=ONE_MONTH_SECONDS)
        self.assertIn(old_file, deleted)
        self.assertFalse(os.path.exists(old_file))

    def test_cleanup_preserves_recent_files(self):
        recent_file = os.path.join(self.test_dir, "recent_export.xlsx")
        with open(recent_file, "w") as f:
            f.write("recent data")

        # Set mtime to 5 days ago (younger than 30 days)
        recent_time = time.time() - (5 * 24 * 60 * 60)
        os.utime(recent_file, (recent_time, recent_time))

        deleted = cleanup_old_files(directories=[self.test_dir], max_age_seconds=ONE_MONTH_SECONDS)
        self.assertEqual(deleted, [])
        self.assertTrue(os.path.exists(recent_file))

    def test_cleanup_ignores_subdirectories(self):
        sub_dir = os.path.join(self.test_dir, "subdir_old")
        os.makedirs(sub_dir)

        # Set mtime of directory to 40 days ago
        past_time = time.time() - (40 * 24 * 60 * 60)
        os.utime(sub_dir, (past_time, past_time))

        deleted = cleanup_old_files(directories=[self.test_dir], max_age_seconds=ONE_MONTH_SECONDS)
        self.assertEqual(deleted, [])
        self.assertTrue(os.path.exists(sub_dir))

    def test_cleanup_handles_nonexistent_directory(self):
        nonexistent = os.path.join(self.test_dir, "nonexistent_dir")
        deleted = cleanup_old_files(directories=[nonexistent])
        self.assertEqual(deleted, [])

    def test_register_exit_cleanup_callable(self):
        # Ensure register_exit_cleanup does not throw
        register_exit_cleanup(directories=[self.test_dir])

    def _file_aged(self, name: str, days: float) -> str:
        path = os.path.join(self.test_dir, name)
        with open(path, "w") as f:
            f.write("data")
        t = time.time() - days * DAY_SECONDS
        os.utime(path, (t, t))
        return path

    def test_default_keeps_one_week(self):
        old = self._file_aged("uploaded_json_old_tree.json", 8)
        recent = self._file_aged("uploaded_json_new_tree.json", 6)
        deleted = cleanup_old_files(directories=[self.test_dir])
        self.assertEqual(DEFAULT_KEEP_DAYS, 7)
        self.assertEqual(deleted, [old])
        self.assertTrue(os.path.exists(recent))

    def test_start_cleanup_clears_at_launch(self):
        old = self._file_aged("old_import.xlsx", 4)
        recent = self._file_aged("recent_import.xlsx", 2)
        deleted = start_cleanup([self.test_dir], keep_days=3)
        self.assertEqual(deleted, [old])
        self.assertFalse(os.path.exists(old))
        self.assertTrue(os.path.exists(recent))

    def test_keep_days_from_env(self):
        saved = os.environ.get(KEEP_DAYS_ENV)
        try:
            os.environ[KEEP_DAYS_ENV] = "3"
            self.assertEqual(keep_days_from_env(), 3.0)
            os.environ[KEEP_DAYS_ENV] = "not a number"
            self.assertEqual(keep_days_from_env(), DEFAULT_KEEP_DAYS)
            os.environ[KEEP_DAYS_ENV] = "-1"
            self.assertEqual(keep_days_from_env(), DEFAULT_KEEP_DAYS)
            del os.environ[KEEP_DAYS_ENV]
            self.assertEqual(keep_days_from_env(), DEFAULT_KEEP_DAYS)
        finally:
            if saved is None:
                os.environ.pop(KEEP_DAYS_ENV, None)
            else:
                os.environ[KEEP_DAYS_ENV] = saved

    def test_start_cleanup_uses_env_when_no_days_given(self):
        saved = os.environ.get(KEEP_DAYS_ENV)
        try:
            os.environ[KEEP_DAYS_ENV] = "1"
            old = self._file_aged("two_days.xlsx", 2)
            self.assertEqual(start_cleanup([self.test_dir]), [old])
        finally:
            if saved is None:
                os.environ.pop(KEEP_DAYS_ENV, None)
            else:
                os.environ[KEEP_DAYS_ENV] = saved


def run() -> bool:
    suite = unittest.defaultTestLoader.loadTestsFromTestCase(TestCleanupOldFiles)
    runner = unittest.TextTestRunner(verbosity=1)
    result = runner.run(suite)
    return result.wasSuccessful()


if __name__ == "__main__":
    success = run()
    sys.exit(0 if success else 1)
