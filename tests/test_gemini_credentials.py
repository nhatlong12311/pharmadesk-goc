import subprocess
import sys
import unittest
import uuid
from pathlib import Path
from unittest.mock import patch

from flask import Flask

import assistant_ai as ai
import gemini_credentials as vault


class CredentialTests(unittest.TestCase):
    def setUp(self):
        app = Flask(__name__)
        app.register_blueprint(ai.blueprint)
        app.register_error_handler(ValueError, lambda exc: ({"ok": False, "msg": str(exc)}, 400))
        self.client = app.test_client()
        self.path = "/api/assistant/credential"

    def test_save_replace_use_and_forget(self):
        entry = {}
        def write(key):
            entry["key"] = key

        with patch.object(vault, "win32cred", object()), \
             patch.object(vault, "read_key", side_effect=lambda: entry.get("key", "")), \
             patch.object(vault, "save_key", side_effect=write), \
             patch.object(vault, "forget_key", side_effect=entry.clear), \
             patch.object(ai, "gemini_answer", return_value="Test reply") as answer:
            self.assertFalse(self.client.get(self.path).json["saved"])
            for value in ("sample-old-key", "sample-new-key"):
                response = self.client.put(self.path, headers={"X-PharmaDesk-Gemini-Key": value})
                self.assertEqual(response.json, {"ok": True, "saved": True, "supported": True})
                self.assertEqual(self.client.get(self.path).json, response.json)
            chat = {"provider": "gemini", "question": "Số PL?", "useSavedKey": True}
            self.assertTrue(self.client.post("/api/assistant/chat", json=chat).json["ok"])
            self.assertEqual(answer.call_args.args[0], "sample-new-key")
            self.client.post("/api/assistant/chat", json=chat, headers={"X-PharmaDesk-Gemini-Key": "sample-once"})
            self.assertEqual(answer.call_args.args[0], "sample-once")
            self.assertEqual(entry["key"], "sample-new-key")
            local = self.client.post("/api/assistant/chat", json={"question": "Báo cáo ADR?", "useSavedKey": True})
            self.assertTrue(local.json["ok"])
            self.assertEqual(answer.call_count, 2)
            for _ in range(2):
                self.assertFalse(self.client.delete(self.path).json["saved"])
            missing = self.client.post("/api/assistant/chat", json=chat)
            self.assertTrue(missing.json["savedKeyMissing"])
            self.assertEqual(missing.status_code, 400)
            self.assertEqual(answer.call_count, 2)

    def test_no_vault_or_invalid_input(self):
        with patch.object(vault, "win32cred", None):
            self.assertEqual(self.client.get(self.path).json, {"ok": True, "saved": False, "supported": False})
            self.assertEqual(self.client.put(self.path).status_code, 400)
            self.assertEqual(self.client.put(self.path, headers={"X-PharmaDesk-Gemini-Key": "sample-only"}).status_code, 503)
            self.assertEqual(self.client.delete(self.path).status_code, 503)
        with patch.object(vault, "read_key", side_effect=AssertionError("unexpected vault read")):
            response = self.client.post("/api/assistant/chat", json={"provider": "gemini", "question": "Hi"})
            self.assertEqual(response.status_code, 400)

    @unittest.skipUnless(sys.platform == "win32", "Requires the Windows credential vault")
    def test_windows_vault_across_processes(self):
        target = "PharmaDesk-Test/" + uuid.uuid4().hex
        base = "import gemini_credentials as v; v.TARGET = " + repr(target) + "; "
        def run(code):
            subprocess.run([sys.executable, "-c", base + code], cwd=Path(vault.__file__).parent, check=True)

        with patch.object(vault, "TARGET", target):
            try:
                self.assertEqual(vault.read_key(), "")
                vault.save_key("fixture-one")
                run("assert v.read_key() == 'fixture-one'; v.save_key('fixture-two')")
                self.assertEqual(vault.read_key(), "fixture-two")
                run("v.forget_key()")
                self.assertEqual(vault.read_key(), "")
            finally:
                vault.forget_key()
