import hashlib
import io
import json
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

import windows_updates as updates


class WindowsUpdatesTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.cache = self.root / "cache"
        self.version = "4.2.10"
        self.data = b"installer fixture"
        self.asset = {"version": self.version, "sha256": hashlib.sha256(self.data).hexdigest(),
                      "size": len(self.data)}

    def public_response(self, url, timeout):
        if url == updates.RELEASES + "/latest/download/windows-update.json":
            return io.BytesIO(json.dumps(self.asset).encode())
        self.assertEqual(url, f"{updates.RELEASES}/download/windows-{self.version}/{updates.ASSET}")
        return io.BytesIO(self.data)

    def test_minor_upgrade_precedes_build_number(self):
        self.assertGreater(updates.version_parts("4.3.0"), updates.version_parts("4.2.53"))

    def test_check_needs_only_public_https(self):
        with patch.object(updates, "open_release_url", side_effect=self.public_response):
            self.assertEqual(updates.latest_release(), (self.version, self.asset))
        self.assertGreater(updates.version_parts(self.version), updates.version_parts("4.2.9"))
        self.assertEqual(updates.installed_version(self.root), "")

    def test_open_only_matching_verified_newer_installer(self):
        with (patch.object(updates, "open_release_url", side_effect=self.public_response) as fetch,
              patch.object(updates, "launch_verified_installer") as launch):
            with self.assertRaises(ValueError):
                updates.download_and_open(self.root, self.cache, "4.2.9")
            self.assertEqual(fetch.call_count, 1)
            updates.download_and_open(self.root, self.cache, self.version)
            self.assertEqual(launch.call_args.args[0].read_bytes(), self.data)
            self.assertEqual(launch.call_args.args[1], self.root)
            launch.reset_mock()
            for field, value in (("sha256", "0" * 64), ("size", len(self.data) - 1)):
                with self.subTest(field=field), patch.dict(self.asset, {field: value}), self.assertRaises(ValueError):
                    updates.download_and_open(self.root, self.cache, self.version)
            launch.assert_not_called()
            self.assertFalse(list(self.cache.glob("*.part")))
            (self.root / updates.VERSION_FILE).write_text("4.2.11")
            fetch.reset_mock()
            with self.assertRaises(ValueError):
                updates.download_and_open(self.root, self.cache, self.version)
            self.assertEqual(fetch.call_count, 1)

    def test_retry_rechecks_manifest_and_reuses_only_intact_download(self):
        with (patch.object(updates, "open_release_url", side_effect=self.public_response) as fetch,
              patch.object(updates, "launch_verified_installer", side_effect=[ValueError("busy"), None, None]) as launch):
            with self.assertRaisesRegex(ValueError, "busy"):
                updates.download_and_open(self.root, self.cache, self.version)
            installer = launch.call_args.args[0]
            fetch.reset_mock()
            updates.download_and_open(self.root, self.cache, self.version)
            self.assertEqual([call.args[0] for call in fetch.call_args_list],
                             [updates.RELEASES + "/latest/download/windows-update.json"])
            self.assertEqual(launch.call_count, 2)
            installer.write_bytes(b"X" * len(self.data))
            fetch.reset_mock()
            updates.download_and_open(self.root, self.cache, self.version)
            self.assertEqual(fetch.call_count, 2)
            self.assertEqual(installer.read_bytes(), self.data)
            self.assertEqual(launch.call_count, 3)

    def test_invalid_manifest_and_no_network(self):
        for field, value in (("version", "../setup"), ("size", False), ("sha256", "")):
            with (self.subTest(field=field), patch.dict(self.asset, {field:value}),
                  patch.object(updates, "open_release_url", side_effect=self.public_response),
                  self.assertRaises(ValueError)):
                updates.latest_release()
        with patch.object(updates, "open_release_url", side_effect=TimeoutError), self.assertRaises(ValueError):
            updates.latest_release()
        self.assertEqual(list(self.root.iterdir()), [])
