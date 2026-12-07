import hashlib
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

import windows_updates as updates


class WindowsUpdatesTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.cache = self.root / "cache"
        self.version = "4.2.10"
        self.data = b"installer fixture"
        self.asset = {"name": updates.ASSET, "id": 123, "state": "uploaded",
                      "digest": "sha256:" + hashlib.sha256(self.data).hexdigest(), "size": len(self.data)}
        self.release = {"tag_name": "windows-" + self.version, "assets": [self.asset]}

    def test_find_published_windows_asset_after_legacy_and_preview_tags(self):
        pages = [[{"tag_name": "4.0.5"}] * 30,
                 [dict(self.release, prerelease=True), dict(self.release, draft=True), self.release]]
        with patch.object(updates, "github_api", side_effect=pages):
            self.assertEqual(updates.latest_release(), (self.version, self.asset))
        self.assertGreater(updates.version_parts(self.version), updates.version_parts("4.2.9"))
        self.assertEqual(updates.installed_version(self.root), "")

    def test_install_requires_current_offer_and_verified_download(self):
        candidate = (self.version, self.asset)
        with (patch.object(updates, "latest_release", return_value=candidate),
              patch.object(updates, "github_api", side_effect=lambda _, output: output.write(self.data)) as download,
              patch.object(updates.subprocess, "Popen") as launch):
            with self.assertRaises(ValueError):
                updates.download_and_open(self.root, self.cache, "4.2.9")
            download.assert_not_called()
            updates.download_and_open(self.root, self.cache, self.version)
            self.assertEqual(Path(launch.call_args.args[0][0]).read_bytes(), self.data)
            self.assertIn("/DIR=" + str(self.root), launch.call_args.args[0])
            launch.reset_mock()
            self.asset["digest"] = "sha256:" + "0" * 64
            with self.assertRaises(ValueError):
                updates.download_and_open(self.root, self.cache, self.version)
            launch.assert_not_called()
            self.assertFalse(list(self.cache.glob("*.part")))
            (self.root / updates.VERSION_FILE).write_text("4.2.11")
            download.reset_mock()
            with self.assertRaises(ValueError):
                updates.download_and_open(self.root, self.cache, self.version)
            download.assert_not_called()

    def test_digest_required_and_offline_check_leaves_files_alone(self):
        self.asset.pop("digest")
        with self.assertRaises(ValueError):
            updates.installer_release(self.release)
        with patch.object(updates.shutil, "which", return_value=None), self.assertRaises(ValueError):
            updates.latest_release()
        self.assertEqual(list(self.root.iterdir()), [])
