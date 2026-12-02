import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from lanvi_config import config_paths, write_config


class ConfigTests(unittest.TestCase):
    def test_frozen_mac_saves_outside_bundle_and_keeps_legacy(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            executable = root / "言传.app/Contents/MacOS"
            executable.mkdir(parents=True)
            legacy = executable / "config.json"
            legacy.write_text('{"user_ip":"test", "extra":"keep"}')
            before = legacy.read_bytes()
            primary, legacy_path, _ = config_paths(executable, root / "home", frozen=True, macos=True)
            self.assertEqual(Path(legacy_path), legacy)
            data = json.loads(legacy.read_text())
            self.assertTrue(write_config(primary, data))
            data["user_ip"] = "changed"
            self.assertTrue(write_config(primary, data))
            self.assertEqual(legacy.read_bytes(), before)
            self.assertEqual(json.loads(Path(primary).read_text()), data)
            self.assertEqual(Path(primary).stat().st_mode & 0o777, 0o600)

    def test_failed_replace_preserves_previous_settings(self):
        with tempfile.TemporaryDirectory() as directory:
            target = Path(directory) / "config.json"
            target.write_text('{"previous":true}')
            with patch("lanvi_config.os.replace", side_effect=OSError("disk unavailable")):
                self.assertFalse(write_config(target, {"replacement": True}))
            self.assertEqual(json.loads(target.read_text()), {"previous": True})
            self.assertEqual(list(target.parent.iterdir()), [target])

    def test_other_platforms_keep_existing_location(self):
        for frozen, macos in [(False, True), (True, False), (False, False)]:
            primary, legacy, _ = config_paths("source", "home", frozen=frozen, macos=macos)
            self.assertEqual(primary, legacy)


if __name__ == "__main__":
    unittest.main()
