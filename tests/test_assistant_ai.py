import json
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
            self.assertIn("Bấm Tổng hợp", reply["answer"])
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

    def cloud(self, question="Bước tiếp theo?", key="example-test-key", **options):
        return self.client.post("/api/assistant/chat",
                                json={"provider": "gemini", "question": question, **options},
                                headers={"X-PharmaDesk-Gemini-Key": key})

    def test_cloud_opt_in_boundary_and_multiturn(self):
        history = [{"role": "user", "content": "Earlier question"}, {"role": "assistant", "content": "Earlier answer"}]
        context = {"module": "tdm", "step": 2, "drugs": 721, "folder": "PRIVATE_FILE", "rpt": 17}
        with patch.object(ai.http.client, "HTTPSConnection") as https, patch.object(ai, "model_request") as local:
            conn = https.return_value
            res = conn.getresponse.return_value
            res.status = 200
            res.read.return_value = b'{"candidates":[{"content":{"parts":[{"text":"private","thought":true},{"text":"hello"}]}}]}'
            response = self.cloud(history=history, context=context)
            self.assertEqual(response.json["answer"], "hello")
            self.assertIsNone(response.json["reference"])
            https.assert_called_with("generativelanguage.googleapis.com", timeout=60)
            method, path, body, headers = conn.request.call_args.args
            self.assertEqual((method, path), ("POST", "/v1beta/models/gemini-3.1-flash-lite:generateContent"))
            self.assertEqual(headers["x-goog-api-key"], "example-test-key")
            payload = json.loads(body)
            self.assertEqual(payload["contents"], [{"role": "user", "parts": [{"text": "Bước tiếp theo?"}]}])
            system = payload["systemInstruction"]["parts"][0]["text"]
            for private in ("721", "Màn hình đang mở", "bước 2/3", "PRIVATE_FILE", "Earlier answer", "example-test-key"):
                self.assertNotIn(private, system)
            response = self.cloud(shareContext=True, shareHistory=True, history=history, context=context)
            self.assertEqual(response.status_code, 200)
            payload = json.loads(conn.request.call_args.args[2])
            self.assertEqual([entry["role"] for entry in payload["contents"]], ["user", "model", "user"])
            self.assertEqual(payload["contents"][1]["parts"][0]["text"], "Earlier answer")
            self.assertIn("721 mã thuốc", payload["systemInstruction"]["parts"][0]["text"])
            self.assertNotIn("PRIVATE_FILE", str(payload))
            self.assertEqual(conn.close.call_count, 2)
            local.assert_not_called()

    def test_cloud_credential_consent_and_offline_isolation(self):
        with patch.object(ai.http.client, "HTTPSConnection") as https:
            self.assertEqual(self.cloud(key="").status_code, 400)
            self.assertEqual(self.cloud(shareContext="false").status_code, 400)
            self.assertEqual(self.cloud(shareHistory=1).status_code, 400)
            self.assertEqual(self.ask("Chào", provider="unexpected").status_code, 400)
            self.assertEqual(self.ask("Báo cáo ADR").status_code, 200)
            https.assert_not_called()

    def test_cloud_failures_are_actionable_and_do_not_echo_credentials(self):
        with patch.object(ai.http.client, "HTTPSConnection") as https:
            conn = https.return_value
            res = conn.getresponse.return_value
            res.read.return_value = b'{"error":"example-test-key"}'
            for upstream, expected, phrase in ((400, 403, "kiểm tra khóa"), (403, 403, "kiểm tra khóa"),
                                               (429, 429, "hạn mức"), (503, 503, "thử lại"), (200, 502, "nội dung")):
                with self.subTest(upstream=upstream):
                    res.status = upstream
                    reply = self.cloud()
                    self.assertEqual(reply.status_code, expected)
                    self.assertIn(phrase, reply.json["msg"])
                    self.assertNotIn("example-test-key", reply.json["msg"])
            conn.getresponse.side_effect = TimeoutError()
            self.assertIn("Internet", self.cloud().json["msg"])
            self.assertEqual(conn.close.call_count, 6)
