from __future__ import annotations

import subprocess
import sys
import unittest
from unittest.mock import patch

from scripts import run_tests_isolated


class IsolatedTestRunnerTest(unittest.TestCase):
    def test_windows_gui_batch_returns_unittest_result_without_forced_exit(self):
        for passed in (True, False):
            with (
                self.subTest(passed=passed),
                patch.object(sys, "platform", "win32"),
                patch.object(run_tests_isolated.os, "_exit") as abrupt_exit,
                patch.object(unittest.defaultTestLoader, "loadTestsFromNames"),
                patch.object(unittest, "TextTestRunner") as runner,
            ):
                runner.return_value.run.return_value.wasSuccessful.return_value = passed
                result = run_tests_isolated.run_batch(
                    [run_tests_isolated.ISOLATED_PREFIX + "test_example"]
                )
                abrupt_exit.assert_not_called()
                self.assertEqual(result, 0 if passed else 1)

    def test_windows_gui_failure_is_not_hidden_by_retry(self):
        name = run_tests_isolated.ISOLATED_PREFIX + "test_example"
        with (
            patch.object(sys, "platform", "win32"),
            patch.object(sys, "argv", ["run_tests_isolated.py"]),
            patch.object(run_tests_isolated, "test_ids", return_value=[name]),
            patch.object(run_tests_isolated.subprocess, "run") as run,
        ):
            run.return_value.returncode = 1
            self.assertEqual(run_tests_isolated.main(), 1)
            run.assert_called_once()

    def test_non_windows_gui_process_exit_is_retried_once(self) -> None:
        test_name = (
            "test_verified_regressions.DesktopLifecycleTest."
            "test_workspace_controls_stay_in_bounds_across_size_matrix"
        )
        results = (
            subprocess.CompletedProcess([], 1),
            subprocess.CompletedProcess([], 0),
        )
        with (
            patch.object(sys, "platform", "darwin"),
            patch.object(sys, "argv", ["run_tests_isolated.py"]),
            patch.object(run_tests_isolated, "test_ids", return_value=[test_name]),
            patch.object(
                run_tests_isolated.subprocess, "run", side_effect=results
            ) as run,
        ):
            self.assertEqual(run_tests_isolated.main(), 0)
        self.assertEqual(run.call_count, 2)


if __name__ == "__main__":
    unittest.main()
