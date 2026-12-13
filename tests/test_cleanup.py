"""
tests/test_cleanup.py
=====================
Unit tests for core/cleanup.py: purging import and export files older than 1 month (30 days).
"""

import os
import shutil
import sys
import tempfile
import time
import unittest

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "src")))

from menu_visualizer.core.cleanup import cleanup_old_files, register_exit_cleanup, ONE_MONTH_SECONDS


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


def run() -> bool:
    suite = unittest.defaultTestLoader.loadTestsFromTestCase(TestCleanupOldFiles)
    runner = unittest.TextTestRunner(verbosity=1)
    result = runner.run(suite)
    return result.wasSuccessful()


if __name__ == "__main__":
    success = run()
    sys.exit(0 if success else 1)
