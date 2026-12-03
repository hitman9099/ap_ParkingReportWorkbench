"""Offline checks for the handoff to the primary portal's manual login."""

from contextlib import contextmanager
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

from patchright.sync_api import TimeoutError as BrowserTimeout

WORKER = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(WORKER), str(WORKER.parents[1])]

from main import verify_primary


class TestPrimaryAuth(TestCase):
    def test_first_interactive_verification_goes_directly_to_login(self):
        self.check_handoff(None, ["manual", "confirm"])

    def test_background_timeout_falls_back_to_manual_login(self):
        self.check_handoff({"tab": [["test-session", "previous"]]}, ["check", "manual", "confirm"])

    def check_handoff(self, saved, expected_steps):
        fresh = {"tab": [["test-session", "confirmed"]]}
        steps = []
        emitted = []
        stored = []

        class Events:
            def send(self, kind, **event):
                emitted.append((kind, event["status"]))

        @contextmanager
        def open_background(profile, browser, snapshot, **kwargs):
            if snapshot == fresh:
                steps.append("confirm")
                yield object(), object()
            else:
                steps.append("check")
                if snapshot == saved and saved is not None:
                    raise BrowserTimeout("Synthetic background launch timed out")
                yield object(), object()

        def open_manual(profile, browser):
            steps.append("manual")
            return fresh

        with (
            TemporaryDirectory() as folder,
            patch("main.load_snapshot", return_value=saved),
            patch("main.open_session", open_background),
            patch("main.capture_interactive", open_manual),
            patch("main.require_verified"),
            patch("main.capture_session", return_value=fresh),
            patch("main.save_snapshot", side_effect=lambda profile, snapshot: stored.append(snapshot)),
        ):
            self.assertEqual(verify_primary(Events(), Path(folder), None, True), 0)

        self.assertEqual(steps, expected_steps)
        self.assertEqual(emitted[-1], ("auth", "verified"))
        self.assertEqual(stored, [fresh])
