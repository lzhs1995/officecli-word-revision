"""Exercise the Windows handle-based change stamp with a real temporary file."""
import os
from pathlib import Path
import tempfile
import unittest

import word_prepared_export as prepared


@unittest.skipUnless(os.name == "nt", "requires Windows file handles")
class WindowsPreparedIdentityTest(unittest.TestCase):
    def test_same_size_write_with_restored_mtime_invalidates_metadata(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder).resolve() / "fixture.bin"
            path.write_bytes(b"before")
            times = path.stat()
            original = prepared.file_record(path)
            prepared.checked(original, content=False)

            path.write_bytes(b"AFTER!")
            os.utime(path, ns=(times.st_atime_ns, times.st_mtime_ns))
            actual = prepared.identity(path)
            for key in ("device", "inode", "bytes", "mtime_ns"):
                self.assertEqual(actual[key], original["identity"][key], key)
            self.assertGreater(original["identity"]["change_time_100ns"], 0)
            self.assertNotEqual(actual["change_time_100ns"], original["identity"]["change_time_100ns"])
            # Isolate the native field even on Python versions where st_ctime
            # begins tracking NTFS ChangeTime instead of file creation time.
            only_old_change_time = dict(actual, change_time_100ns=original["identity"]["change_time_100ns"])
            with self.assertRaisesRegex(ValueError, "identity or bytes changed"):
                prepared.checked(dict(original, identity=only_old_change_time), content=False)
            with self.assertRaisesRegex(ValueError, "identity or bytes changed"):
                prepared.checked(original, content=False)


if __name__ == "__main__":
    unittest.main()
