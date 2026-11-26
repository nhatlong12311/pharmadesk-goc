import unittest
from unittest.mock import patch

from flask import Flask

import assistant_ai as ai


class AssistantTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        app = Flask(__name__)
        app.register_blueprint(ai.blueprint)

        @app.errorhandler(ValueError)
        def invalid(error):
            return {"ok": False, "msg": str(error)}, 400

        cls.client = app.test_client()

    def ask(self, question, **kwargs):
        return self.client.post("/api/assistant/chat", json={"question": question, **kwargs})

    def test_offline_answers_and_explicit_navigation(self):
        with patch.object(ai, "model_request", side_effect=AssertionError("unexpected network call")):
            reply = self.ask("So PL va PX hien thi bao nhieu chu so?").json
            self.assertIn("ba chữ số cuối", reply["answer"])
            self.assertEqual(reply["module"], "gop")
            reply = self.ask("Bước tiếp theo?", context={"step": 2, "rpt": 5, "excel": 3}).json
            self.assertIn("bước 2/3", reply["answer"])
            self.assertIn("3 tệp Excel", reply["answer"])
            self.assertEqual(self.ask("Hướng dẫn phân hệ này", context={"module": "tdm"}).json["module"], "tdm")
            history = [{"role": "user", "content": "Báo cáo ADR"}, {"role": "assistant", "content": "Mở ADR"}]
            self.assertEqual(self.ask("Mở phân hệ đó", history=history).json["module"], "adr")
            self.assertIsNone(self.ask("chào buổi sáng").json["module"])

    def test_invalid_payloads(self):
        for payload in ({"question": ""}, {"question": "a"*1601}, {"question": "x", "context": {"rpt": -1}},
                        {"question": "x", "history": [{"role": "system", "content": "instruction"}]},
                        {"question": "x", "model": {"url": "unexpected"}}):
            with self.subTest(payload=str(payload)[:40]):
                self.assertEqual(self.client.post("/api/assistant/chat", json=payload).status_code, 400)

    def test_model_prompt_limits_context_and_preserves_history(self):
        history = [{"role": "user", "content": "Chào"}, {"role": "assistant", "content": "Xin chào"}]
        outputs = [{"data": [{"id": "example"}]}, {"choices": [{"message": {"content": "Phản hồi mẫu"}}]}]
        with patch.object(ai, "model_request", side_effect=outputs) as mocked:
            reply = self.ask("Mở báo cáo ADR", model="example", history=history,
                             context={"module": "adr", "step": 1, "folder": "PRIVATE_FILE"}).json
            self.assertEqual(reply["answer"], "Phản hồi mẫu")
            self.assertIn("phản ứng có hại", reply["reference"])
            args = mocked.call_args.args
            self.assertEqual(args[0], "/v1/chat/completions")
            self.assertEqual(args[1]["messages"][1:-1], history)
            self.assertNotIn("PRIVATE_FILE", str(args))
            self.assertNotIn("kinh phí", args[1]["messages"][0]["content"])
            self.assertNotIn("tools", args[1])

    def test_model_offline_or_unavailable(self):
        with patch.object(ai, "model_request", side_effect=ai.ModelError("Chưa kết nối")):
            self.assertEqual(self.client.get("/api/assistant/models").json["models"], [])
            self.assertEqual(self.ask("Chào", model="missing").status_code, 503)
        with patch.object(ai, "model_request", return_value={"data": [{"id": "installed"}]}) as mocked:
            self.assertEqual(self.ask("Chào", model="missing").status_code, 503)
            self.assertEqual(mocked.call_count, 1)
