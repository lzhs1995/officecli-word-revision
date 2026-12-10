"""Physical Word lock timing with temporary files; no native application calls."""

from __future__ import annotations

from contextlib import contextmanager
import json
import os
from pathlib import Path
import select
import subprocess
import sys
import tempfile
import threading
import time
import unittest
from unittest.mock import patch

import word_runtime as runtime

if os.name == "posix":
    import fcntl


@unittest.skipUnless(os.name == "posix", "Exercises real POSIX flock semantics")
class WordLockMeasurementTest(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory(prefix="word-lock-measurement-")
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name).resolve()
        self.lock = self.root / "worker.lock"
        home = patch.object(Path, "home", return_value=self.root)
        home.start()
        self.addCleanup(home.stop)

    def assert_no_bounds(self, measurement):
        self.assertIsNone(measurement["physical_hold_lower_ns"])
        self.assertIsNone(measurement["physical_hold_upper_ns"])

    def assert_released(self, measurement, path=None):
        path = path or self.lock
        self.assertEqual(measurement["schema"], "word-lock-measurement-v1")
        self.assertEqual(measurement["kind"], "physical")
        self.assertEqual(measurement["backend"], "flock")
        self.assertEqual(measurement["clock"], "monotonic_ns")
        self.assertEqual(measurement["pid"], os.getpid())
        self.assertEqual(measurement["thread_id"], threading.get_ident())
        self.assertEqual(measurement["lock_path"], str(path.resolve()))
        identity = path.stat()
        self.assertEqual(measurement["lock_identity"],
                         {"device": identity.st_dev, "inode": identity.st_ino})
        self.assertEqual(measurement["state"], "RELEASED")
        points = [measurement[name] for name in (
            "wait_started_ns", "acquire_before_ns", "acquire_after_ns",
            "release_before_ns", "release_after_ns")]
        self.assertTrue(all(type(point) is int for point in points))
        self.assertEqual(points, sorted(points))
        self.assertIs(type(measurement["wait_duration_ns"]), int)
        self.assertGreaterEqual(measurement["wait_duration_ns"], 0)
        self.assertGreaterEqual(measurement["acquire_attempts"], 1)
        self.assertEqual(measurement["physical_hold_lower_ns"],
                         measurement["release_before_ns"] - measurement["acquire_after_ns"])
        self.assertEqual(measurement["physical_hold_upper_ns"],
                         measurement["release_after_ns"] - measurement["acquire_before_ns"])
        self.assertGreaterEqual(measurement["physical_hold_lower_ns"], 0)
        self.assertLessEqual(measurement["physical_hold_lower_ns"],
                             measurement["physical_hold_upper_ns"])

    def assert_available_after_fd_close(self, path=None):
        """A new open description must acquire without relying on thread-local state."""
        with (path or self.lock).open("a+") as handle:
            fcntl.flock(handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
            fcntl.flock(handle.fileno(), fcntl.LOCK_UN)

    @contextmanager
    def thread_holder(self):
        ready, release = threading.Event(), threading.Event()
        errors = []

        def hold():
            try:
                with runtime.word_lock("thread-holder", path=self.lock, timeout=3):
                    ready.set()
                    if not release.wait(10):
                        raise TimeoutError("test did not release its temporary holder")
            except BaseException as error:
                errors.append(error)
                ready.set()

        thread = threading.Thread(target=hold, daemon=True)
        thread.start()
        try:
            self.assertTrue(ready.wait(10), "holder did not reach the temporary lock")
            self.assertEqual(errors, [])
            yield release
        finally:
            release.set()
            thread.join(timeout=10)
            self.assertFalse(thread.is_alive(), "temporary holder did not exit")
            self.assertEqual(errors, [])

    @contextmanager
    def process_holder(self):
        # A fresh interpreter avoids inheriting the parent's descriptors or _HELD.
        code = """
import fcntl, sys
with open(sys.argv[1], 'a+') as handle:
    fcntl.flock(handle.fileno(), fcntl.LOCK_EX)
    print('READY', flush=True)
    try:
        if sys.stdin.readline().strip() != 'RELEASE':
            raise RuntimeError('missing release handshake')
    finally:
        fcntl.flock(handle.fileno(), fcntl.LOCK_UN)
print('RELEASED', flush=True)
"""
        process = subprocess.Popen(
            [sys.executable, "-I", "-B", "-c", code, str(self.lock)],
            stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
            text=True,
        )
        sent = False

        def release():
            nonlocal sent
            if not sent and process.poll() is None:
                process.stdin.write("RELEASE\n")
                process.stdin.flush()
                sent = True

        try:
            readable, _, _ = select.select([process.stdout], [], [], 10)
            self.assertTrue(readable, "child did not report acquiring the temporary lock")
            self.assertEqual(process.stdout.readline().strip(), "READY")
            yield release
        finally:
            try:
                release()
                output, errors = process.communicate(timeout=10)
            except (subprocess.TimeoutExpired, BrokenPipeError):
                process.kill()
                output, errors = process.communicate(timeout=10)
                self.fail("temporary child did not settle: " + output + errors)
            self.assertEqual(process.returncode, 0, output + errors)
            self.assertIn("RELEASED", output)

    def test_normal_lock_reports_successful_syscall_bounds(self):
        measurement = {}
        with runtime.word_lock("normal", path=self.lock, measurement=measurement) as value:
            entered = time.monotonic_ns()
            self.assertIsNone(value)
            self.assertEqual(measurement["state"], "ACQUIRED")
            self.assert_no_bounds(measurement)
            self.assertIsNone(measurement["release_before_ns"])
            self.assertIsNone(measurement["release_after_ns"])
            leaving = time.monotonic_ns()
        self.assert_released(measurement)
        self.assertLessEqual(measurement["acquire_after_ns"], entered)
        self.assertLessEqual(leaving, measurement["release_before_ns"])
        json.dumps(measurement)  # Callers can persist the plain diagnostic record.

    def test_same_thread_reentry_never_reports_a_second_physical_hold(self):
        outer, inner = {}, {}
        with runtime.word_lock("outer", path=self.lock, measurement=outer):
            with runtime.word_lock("inner", path=self.lock, measurement=inner):
                self.assertEqual(inner["kind"], "reentrant")
                self.assertEqual(inner["state"], "REENTRANT")
                self.assert_no_bounds(inner)
            self.assertEqual(outer["state"], "ACQUIRED")
            self.assert_no_bounds(outer)
        self.assertEqual(inner["state"], "REENTRANT")
        self.assert_no_bounds(inner)
        self.assert_released(outer)

    def test_body_cannot_replace_actual_measurement_with_its_own_values(self):
        for alteration in ("clear", "replace"):
            with self.subTest(alteration=alteration):
                measurement = {}
                with runtime.word_lock("caller-edit", path=self.lock, measurement=measurement):
                    acquired = measurement["acquire_after_ns"]
                    if alteration == "clear":
                        measurement.clear()
                    else:
                        measurement.update(state="RELEASED", acquire_after_ns=-1,
                                           physical_hold_lower_ns=-1, physical_hold_upper_ns=-1)
                self.assert_released(measurement)
                self.assertEqual(measurement["acquire_after_ns"], acquired)

    def test_reentrant_body_cannot_claim_a_physical_release(self):
        inner = {}
        with runtime.word_lock("outer", path=self.lock):
            with runtime.word_lock("inner", path=self.lock, measurement=inner):
                inner.clear()
                inner.update(kind="physical", state="RELEASED",
                             physical_hold_lower_ns=1, physical_hold_upper_ns=1)
            self.assertEqual(inner["kind"], "reentrant")
            self.assertEqual(inner["state"], "REENTRANT")
            self.assert_no_bounds(inner)

    def assert_contended_acquisition(self, release):
        measurement, blocked = {}, []
        real_flock = fcntl.flock

        def observed_flock(fd, operation):
            try:
                return real_flock(fd, operation)
            except BlockingIOError:
                blocked.append(True)
                release()
                raise

        with patch.object(fcntl, "flock", side_effect=observed_flock):
            with runtime.word_lock("contender", path=self.lock, timeout=5,
                                   measurement=measurement):
                self.assertTrue(blocked, "no real OS contention was observed")
                self.assertEqual(measurement["kind"], "physical")
        self.assert_released(measurement)
        self.assertGreaterEqual(measurement["acquire_attempts"], 2)
        self.assertGreater(measurement["wait_duration_ns"], 0)

    def test_other_thread_really_contends_on_the_same_inode(self):
        with self.thread_holder() as release:
            self.assert_contended_acquisition(release.set)

    def test_other_process_really_contends_on_the_same_inode(self):
        with self.process_holder() as release:
            self.assert_contended_acquisition(release)

    def test_timeout_has_no_successful_acquisition_or_physical_bounds(self):
        measurement = {}
        with self.thread_holder():
            with self.assertRaises(TimeoutError):
                with runtime.word_lock("timeout", path=self.lock, timeout=.02,
                                       measurement=measurement):
                    self.fail("contended timeout entered the body")
        self.assertEqual(measurement["state"], "NOT_ACQUIRED")
        self.assertGreaterEqual(measurement["acquire_attempts"], 1)
        self.assertGreater(measurement["wait_duration_ns"], 0)
        for name in ("acquire_before_ns", "acquire_after_ns", "release_before_ns",
                     "release_after_ns"):
            self.assertIsNone(measurement[name], name)
        self.assert_no_bounds(measurement)
        self.assert_available_after_fd_close()

    def test_body_exception_still_reports_confirmed_explicit_unlock(self):
        class BodyFailure(Exception):
            pass

        measurement = {}
        with self.assertRaisesRegex(BodyFailure, "body failure"):
            with runtime.word_lock("body-error", path=self.lock, measurement=measurement):
                raise BodyFailure("body failure")
        self.assert_released(measurement)
        following = {}
        with runtime.word_lock("following", path=self.lock, measurement=following):
            self.assertEqual(following["kind"], "physical")
        self.assert_released(following)

    def test_legacy_call_and_unmeasured_reentry_remain_compatible(self):
        with runtime.word_lock("legacy", 3, self.lock) as value:
            self.assertIsNone(value)
            with runtime.word_lock("legacy-inner", path=self.lock):
                self.assertEqual(json.loads(self.lock.read_text())["owner"], "legacy")
        self.assert_available_after_fd_close()

    def test_pending_after_acquisition_is_not_reported_as_explicit_release(self):
        lock = self.root / ".cache/wordrev/word-automation.lock"
        pending = self.root / ".cache/wordrev/word-automation.pending.json"
        pending.parent.mkdir(parents=True)
        pending.write_text('{"reason":"temporary test fixture"}')
        measurement = {}
        with self.assertRaisesRegex(RuntimeError, "WORD_RECOVERY_REQUIRED"):
            with runtime.word_lock("pending", path=lock, measurement=measurement):
                self.fail("pending state entered the body")
        self.assertEqual(measurement["state"], "RELEASE_UNCONFIRMED")
        self.assertIsInstance(measurement["acquire_after_ns"], int)
        self.assert_no_bounds(measurement)
        self.assert_available_after_fd_close(lock)
        allowed = {}
        with runtime.word_lock("allowed", path=lock, _allow_pending=True,
                               measurement=allowed):
            pass
        self.assert_released(allowed, lock)
        self.assertTrue(pending.exists())

    def test_metadata_write_error_after_acquisition_has_no_release_bounds(self):
        measurement = {}
        with patch.object(runtime.json, "dump", side_effect=OSError("metadata write failed")):
            with self.assertRaisesRegex(OSError, "metadata write failed"):
                with runtime.word_lock("metadata-error", path=self.lock,
                                       measurement=measurement):
                    self.fail("metadata failure entered the body")
        self.assertEqual(measurement["state"], "RELEASE_UNCONFIRMED")
        self.assertIsInstance(measurement["acquire_after_ns"], int)
        self.assert_no_bounds(measurement)
        self.assert_available_after_fd_close()

    def test_metadata_fsync_error_after_acquisition_has_no_release_bounds(self):
        measurement = {}
        with patch.object(runtime.os, "fsync", side_effect=OSError("metadata fsync failed")):
            with self.assertRaisesRegex(OSError, "metadata fsync failed"):
                with runtime.word_lock("fsync-error", path=self.lock, measurement=measurement):
                    self.fail("fsync failure entered the body")
        self.assertEqual(measurement["state"], "RELEASE_UNCONFIRMED")
        self.assert_no_bounds(measurement)
        self.assert_available_after_fd_close()

    def test_unlock_error_has_no_confirmed_release_or_bounds(self):
        real_flock = fcntl.flock
        measurement = {}

        def fail_unlock(fd, operation):
            if operation == fcntl.LOCK_UN:
                raise OSError("explicit unlock failed")
            return real_flock(fd, operation)

        with patch.object(fcntl, "flock", side_effect=fail_unlock):
            with self.assertRaisesRegex(OSError, "explicit unlock failed"):
                with runtime.word_lock("unlock-error", path=self.lock, measurement=measurement):
                    pass
        self.assertEqual(measurement["state"], "RELEASE_UNCONFIRMED")
        self.assertIsNone(measurement["release_after_ns"])
        self.assert_no_bounds(measurement)
        self.assert_available_after_fd_close()

    def test_invalid_measurement_is_rejected_before_creating_a_lock(self):
        class DictSubclass(dict):
            pass

        values = [{"old": "receipt"}, [], (), False, 0, "", DictSubclass()]
        for index, value in enumerate(values):
            with self.subTest(value=repr(value), type=type(value).__name__):
                path = self.root / ("never-created-" + str(index)) / "lock"
                with self.assertRaises((TypeError, ValueError)):
                    with runtime.word_lock("invalid", path=path, measurement=value):
                        self.fail("invalid diagnostic target entered the body")
                self.assertFalse(path.parent.exists())
        self.assertEqual(values[0], {"old": "receipt"})


if __name__ == "__main__":
    unittest.main()
