"""Vietnamese product help with optional local or Gemini chat."""
import http.client
import json
import os
import re
import threading

from flask import Blueprint, jsonify, request

import gemini_credentials as credentials
from common import norm

blueprint = Blueprint("assistant_ai", __name__, url_prefix="/api/assistant")
_MODEL_SLOT = threading.BoundedSemaphore(1)
MODULES = {"gop": "Tổng hợp phiếu", "tru": "Trừ tổng", "abc": "Báo cáo ABC/VEN",
           "ttt": "Tương tác thuốc", "tdm": "TDM", "adr": "Báo cáo ADR"}
# Each entry describes a screen or a verified operation. Aliases are matched as whole phrases.
TOPICS = (
    ("numbers", "gop", ("số phiếu", "pl", "px", "ba chữ số", "quy tắc hiển thị"),
     "Phiếu lĩnh của một khoa hiển thị ba chữ số cuối của số PL. Khi gộp từ hai khoa nhận, phiếu bồi hoàn tủ trực hiển thị ba chữ số cuối của số PX. Các số trùng chỉ in một lần, theo thứ tự đọc phiếu."),
    ("wards", "gop", ("bồi hoàn", "tủ trực", "nhiều khoa", "một khoa", "khoa nhận", "phân loại"),
     "PharmaDesk đọc khoa nhận trong các phiếu. Một khoa nhận tạo phiếu lĩnh khoa. Từ hai khoa nhận khác nhau, phần mềm lập phiếu bồi hoàn tủ trực. Nếu còn thiếu khoa nhận khiến loại phiếu chưa rõ, hãy kiểm tra tệp được nêu trong thông báo."),
    ("gop", "gop", ("gộp phiếu", "tổng hợp phiếu", "chọn thư mục", "nhập phiếu", "file rpt", "tệp rpt", "crystal reports"),
     "PharmaDesk tự nhận diện phiếu trong thư mục đã lưu hoặc thư mục RPT cạnh phần mềm. Bấm “Tổng hợp” để quét lại và chạy ngay. “Làm mới” bắt đầu phiên mới và quét lại thư mục. Có thể đổi thư mục trong “Thư mục và danh sách phiếu”. Sau khi gộp, kiểm tra kết quả rồi tải Excel hoặc in. Để đọc RPT, máy Windows cần Crystal Reports 10 RDC."),
    ("reset", "gop", ("làm mới", "làm sạch", "bắt đầu lại", "đặt lại", "làm lại phiên"),
     "Bấm “Làm mới” để bắt đầu phiên mới và quét lại thư mục. Nút đỏ “Làm sạch” dọn phiên và xóa vĩnh viễn các tệp RPT gốc trong thư mục nguồn cùng các thư mục con sau khi bạn xác nhận. Phần mềm cũng xóa Excel trùng tên phiếu RPT trong cùng thư mục, Excel trong Excel_xuat, báo cáo tổng hợp và các bản tạm của phiên."),
    ("print", "gop", ("in kết quả", "tải excel", "in phiếu", "xuất phiếu", "mở bằng excel", "mở excel"),
     "Sau khi tổng hợp xong, bấm “Mở Excel” cạnh “Tổng hợp” để mở tệp kết quả. Trong phần Kết quả, chọn “Tải Excel” hoặc “In”."),
    ("tru", "tru", ("trừ tổng", "chênh lệch", "đối chiếu hai phiếu", "so sánh hai phiếu"),
     "Trong Trừ tổng, chọn phiếu RPT sau. Có thể bỏ trống phiếu trước để lấy số lượng ban đầu bằng 0, hoặc chọn phiếu trước cùng phạm vi khoa hoặc kho, rồi bấm “Tổng hợp”. Số dương là lượng tăng, số âm là lượng giảm. Bạn có thể tải bảng đối chiếu hoặc mở bản in."),
    ("abc", "abc", ("abc", "ven", "phân hạng", "kinh phí", "sử dụng thuốc"),
     "Trong Báo cáo ABC/VEN, chọn kỳ báo cáo và nguồn Excel. Nếu dùng bốn tệp, rà soát các mã thuốc cần đối chiếu rồi xác nhận trước khi xuất. Phân hệ cũng hỗ trợ so sánh kinh phí giữa các tháng."),
    ("ttt", "ttt", ("ttt", "tương tác", "chống chỉ định", "dữ liệu kê đơn"),
     "Trong Tương tác thuốc, nhập dữ liệu kê đơn để rà soát cặp thuốc chống chỉ định. Bạn có thể mở bảng cơ chế, hậu quả và xử trí, kiểm tra các cặp đã phát hiện rồi xuất báo cáo Word."),
    ("tdm", "tdm", ("tdm", "nồng độ", "vancomycin", "aminoglycosid", "liều dùng"),
     "Trong TDM, chọn thuốc và chế độ tính phù hợp rồi nhập số liệu cùng thời điểm lấy mẫu vào biểu mẫu. Phân hệ có các công cụ cho vancomycin và aminoglycosid. Dược sĩ phụ trách cần kiểm tra dữ liệu và diễn giải kết quả."),
    ("adr", "adr", ("adr", "phản ứng có hại", "phản ứng bất lợi", "bản nháp", "tác dụng phụ"),
     "Báo cáo ADR dùng để ghi nhận phản ứng có hại của thuốc. Mở phân hệ này và điền những thông tin hiện có vào biểu mẫu. Dùng “Lưu bản nháp” để tiếp tục sau. Khi đã rà soát, chọn “Tạo báo cáo ADR” để xuất mẫu PDF và bản Word có thể chỉnh sửa."),
)
STEPS = ("Nếu chưa thấy phiếu, hãy thêm RPT vào thư mục nguồn hoặc bấm Làm mới.",
         "Đã nhận diện phiếu. Bấm Tổng hợp để chạy.",
         "Đang xem kết quả. Bạn có thể tải Excel hoặc in.")
PROGRESS = ("bước tiếp", "bước nào", "tiến độ", "phiên hiện tại", "phiên này", "bao nhiêu tệp", "bao nhiêu file", "bao nhiêu mã thuốc", "bao nhiêu phiếu rpt", "làm gì tiếp", "đã nạp")
FALLBACK = ("Bạn muốn hỏi về thao tác nào trong PharmaDesk? Mình có thể tra cứu cách gộp phiếu, "
            "quy tắc PL/PX, Trừ tổng, ABC/VEN, tương tác thuốc, TDM hoặc báo cáo ADR.")


def phrase_in(phrase, normalized):
    return " " + norm(phrase) + " " in " " + normalized + " "


def find_topic(question):
    normalized = norm(question)
    scores = [sum(len(alias.split()) for alias in topic[2] if phrase_in(alias, normalized)) for topic in TOPICS]
    return TOPICS[scores.index(max(scores))] if max(scores) else None


def session_context(raw):
    if not isinstance(raw, dict):
        raise ValueError("Ngữ cảnh phiên không hợp lệ.")
    module, step = raw.get("module", "gop"), raw.get("step", 1)
    if not isinstance(module, str) or module not in MODULES or type(step) is not int or not 1 <= step <= 3:
        raise ValueError("Phân hệ hoặc bước không hợp lệ.")
    counts = []
    for key, label in (("rpt", "phiếu RPT"), ("excel", "tệp Excel"), ("drugs", "mã thuốc đã gộp")):
        n = raw.get(key)
        if n is not None:
            if type(n) is not int or not 0 <= n <= 10**9:
                raise ValueError("Số đếm không hợp lệ.")
            counts.append(f"{n} {label}")
    summary = STEPS[step-1]
    if counts:
        summary += "\nDữ liệu phiên gồm " + ", ".join(counts) + "."
    return module, summary


def local_help(question, context, history):
    module, summary = context
    q = norm(question)
    if any(phrase_in(phrase, q) for phrase in PROGRESS):
        return summary, "gop"
    topic = find_topic(question)
    if not topic and any(phrase_in(phrase, q) for phrase in ("phân hệ này", "màn hình này", "trang này")):
        topic = next(t for t in TOPICS if t[0] == module)
    if not topic and q in ("mo", "mo giup minh", "mo phan he do", "o dau", "vao dau"):
        for msg in reversed(history):
            if msg["role"] == "user":
                topic = find_topic(msg["content"])
                if topic:
                    break
    if topic:
        return topic[3], topic[1]
    return FALLBACK, None


class ModelError(Exception):
    pass


def model_request(path, payload=None, timeout=2):
    # A loopback port is configured on the machine, never through the browser.
    try:
        port = int(os.getenv("PHARMADESK_AI_PORT", "11434"))
        if not 1 <= port <= 65535:
            raise ValueError()
    except ValueError as exc:
        raise ModelError("PHARMADESK_AI_PORT phải là số cổng từ 1 đến 65535.") from exc
    connection = http.client.HTTPConnection("127.0.0.1", port, timeout=timeout)
    try:
        body = json.dumps(payload, ensure_ascii=False).encode() if payload is not None else None
        connection.request("POST" if body is not None else "GET", path, body, {"Content-Type": "application/json"})
        response = connection.getresponse()
        if response.status != 200:
            raise ModelError("Dịch vụ mô hình chưa sẵn sàng. Hãy kiểm tra mô hình đang chạy rồi thử lại.")
        data = response.read(1024 * 1024 + 1)
        if len(data) > 1024 * 1024:
            raise ModelError("Phản hồi của mô hình quá dài.")
        value = json.loads(data)
        if not isinstance(value, dict):
            raise ValueError()
        return value
    except (OSError, http.client.HTTPException, ValueError) as exc:
        raise ModelError("Chưa nhận được phản hồi từ mô hình trên máy. Bạn vẫn có thể dùng Tra cứu tích hợp.") from exc
    finally:
        connection.close()


class GeminiError(Exception):
    def __init__(self, message, status):
        super().__init__(message)
        self.status = status


def validate_key(key):
    if not re.fullmatch(r"[!-~]{1,512}", key):
        raise ValueError("Hãy dán khóa API từ Google AI Studio vào mục Nguồn trả lời.")
    return key


@blueprint.errorhandler(credentials.CredentialStoreError)
def credential_error(exc):
    return jsonify(ok=False, supported=credentials.win32cred is not None, msg=str(exc)), 503


@blueprint.route("/credential", methods=["GET", "PUT", "DELETE"])
def gemini_credential():
    if request.method == "PUT":
        credentials.save_key(validate_key(request.headers.get("X-PharmaDesk-Gemini-Key", "")))
        saved = True
    elif request.method == "DELETE":
        credentials.forget_key()
        saved = False
    else:
        saved = credentials.win32cred is not None and bool(credentials.read_key())
    return jsonify(ok=True, supported=credentials.win32cred is not None, saved=saved)


def gemini_answer(key, system, history, question):
    validate_key(key)
    contents = [{"role": "model" if msg["role"] == "assistant" else "user",
                 "parts": [{"text": msg["content"]}]} for msg in history]
    contents.append({"role": "user", "parts": [{"text": question}]})
    payload = {"systemInstruction": {"parts": [{"text": system}]}, "contents": contents,
               "generationConfig": {"temperature": 0.25, "maxOutputTokens": 2400}}
    connection = http.client.HTTPSConnection("generativelanguage.googleapis.com", timeout=60)
    try:
        connection.request("POST", "/v1beta/models/gemini-3.1-flash-lite:generateContent",
                           json.dumps(payload).encode(), {"Content-Type": "application/json", "x-goog-api-key": key})
        response = connection.getresponse()
        if response.status in (400, 401, 403):
            raise GeminiError("Google từ chối yêu cầu. Hãy kiểm tra khóa và quyền dùng Gemini API trong Google AI Studio.", 403)
        if response.status == 429:
            raise GeminiError("Google báo đã chạm hạn mức. Hãy kiểm tra hạn mức của dự án trong AI Studio hoặc thử lại sau.", 429)
        if response.status != 200:
            raise GeminiError("Dịch vụ Gemini chưa sẵn sàng. Hãy thử lại sau.", 503)
        raw = response.read(1024 * 1024 + 1)
        if len(raw) > 1024 * 1024:
            raise GeminiError("Phản hồi Gemini quá dài. Hãy rút gọn câu hỏi.", 502)
        result = json.loads(raw)
        candidates = result.get("candidates") if isinstance(result, dict) else None
        first = candidates[0] if isinstance(candidates, list) and candidates else None
        content = first.get("content") if isinstance(first, dict) else None
        parts = content.get("parts") if isinstance(content, dict) else None
        if not isinstance(parts, list):
            parts = []
        answer = "".join(p["text"] for p in parts if isinstance(p, dict) and
                         not p.get("thought") and isinstance(p.get("text"), str)).strip()
        if not answer:
            raise GeminiError("Gemini chưa trả về nội dung. Hãy thử diễn đạt lại câu hỏi.", 502)
        return answer[:8000]
    except (OSError, http.client.HTTPException, ValueError) as exc:
        raise GeminiError("Chưa nhận được phản hồi từ Google. Hãy kiểm tra kết nối Internet rồi thử lại.", 503) from exc
    finally:
        connection.close()


def available_models():
    rows = model_request("/v1/models").get("data")
    if not isinstance(rows, list):
        raise ModelError("Dịch vụ mô hình trả về danh sách không hợp lệ.")
    names = [r.get("id") for r in rows if isinstance(r, dict)]
    return list(dict.fromkeys(n for n in names if isinstance(n, str) and 0 < len(n) <= 200
                              and "cloud" not in n.lower() and "embed" not in n.lower()))[:64]


@blueprint.get("/models")
def models():
    try:
        return jsonify(ok=True, models=available_models())
    except ModelError as exc:
        return jsonify(ok=True, models=[], detail=str(exc))


def read_turn(body):
    if not isinstance(body, dict):
        raise ValueError("Yêu cầu trò chuyện không hợp lệ.")
    question, model, history = body.get("question"), body.get("model", ""), body.get("history", [])
    provider = body.get("provider", "local")
    if provider not in ("gemini", "local"):
        raise ValueError("Nguồn trả lời không hợp lệ.")
    raw_context = body.get("context", {})
    if provider == "gemini":
        for flag in ("shareContext", "shareHistory", "useSavedKey"):
            if type(body.get(flag, False)) is not bool:
                raise ValueError("Tùy chọn chia sẻ không hợp lệ.")
        if not body.get("shareHistory"):
            history = []
        context = session_context(raw_context) if body.get("shareContext") else None
    else:
        context = session_context(raw_context)
    if not isinstance(question, str) or not 1 <= len(question.strip()) <= 1600:
        raise ValueError("Nhập câu hỏi từ 1 đến 1.600 ký tự.")
    if not isinstance(model, str) or len(model) > 200 or not isinstance(history, list) or len(history) > 8 or len(history) % 2:
        raise ValueError("Mô hình hoặc lịch sử trò chuyện không hợp lệ.")
    messages = []
    for i, message in enumerate(history):
        role = ("user", "assistant")[i % 2]
        if not isinstance(message, dict) or message.get("role") != role:
            raise ValueError("Thứ tự hội thoại không hợp lệ.")
        content = message.get("content")
        if not isinstance(content, str) or not 1 <= len(content) <= 1600:
            raise ValueError("Lượt trò chuyện quá dài hoặc trống.")
        messages.append({"role": role, "content": content})
    return question.strip(), provider, model, messages, context


@blueprint.post("/chat")
def chat():
    body = request.get_json(silent=True)
    question, provider, model, history, context = read_turn(body)
    if context is None:
        topic = find_topic(question)
        guide, module = (topic[3], topic[1]) if topic else (FALLBACK, None)
    else:
        guide, module = local_help(question, context, history)
    if provider == "local" and not model:
        return jsonify(ok=True, answer=guide, module=module)
    if not _MODEL_SLOT.acquire(blocking=False):
        return jsonify(ok=False, msg="Mô hình đang trả lời một câu hỏi khác. Hãy thử lại sau."), 429
    try:
        documentation = guide if module else "\n".join(t[3] for t in TOPICS)
        system = ("Bạn là trợ lý hướng dẫn sử dụng PharmaDesk. Trả lời ngắn gọn bằng tiếng Việt. "
                  "Dùng đúng tài liệu liên quan bên dưới. Khi thiếu thông tin hãy nói rõ. "
                  "Bạn chỉ hướng dẫn thao tác, không tự thay đổi dữ liệu, chẩn đoán hay chỉ định liều.\n"
                  "Tài liệu liên quan: " + documentation)
        if context:
            system += "\nMàn hình đang mở: " + MODULES[context[0]]
            if not module or module == "gop":
                system += "\n" + context[1]
        else:
            system += "\nNgười dùng chưa chia sẻ tình trạng phiên. Nếu cần, hướng dẫn họ bật “Gửi thông tin phiên”."
        if provider == "gemini":
            key = request.headers.get("X-PharmaDesk-Gemini-Key", "")
            if not key and body.get("useSavedKey"):
                key = credentials.read_key()
                if not key:
                    return jsonify(ok=False, savedKeyMissing=True, msg="Khóa đã lưu đã được xóa. Hãy nhập lại khóa Gemini."), 400
            answer = gemini_answer(key, system, history, question)
            return jsonify(ok=True, answer=answer, module=module, reference=guide if module else None)
        if model not in available_models():
            raise ModelError("Mô hình đã chọn không có trên máy. Hãy làm mới danh sách mô hình.")
        messages = [{"role": "system", "content": system}, *history, {"role": "user", "content": question}]
        result = model_request("/v1/chat/completions", {"model": model, "messages": messages,
                               "stream": False, "temperature": 0.25, "max_tokens": 480}, timeout=120)
        choices = result.get("choices")
        msg = choices[0].get("message") if isinstance(choices, list) and choices and isinstance(choices[0], dict) else None
        answer = msg.get("content") if isinstance(msg, dict) else None
        if not isinstance(answer, str) or not answer.strip():
            raise ModelError("Mô hình trả lời trống. Hãy rút gọn câu hỏi hoặc đổi mô hình.")
        return jsonify(ok=True, answer=answer.strip()[:8000], module=module, reference=guide if module else None)
    except GeminiError as exc:
        return jsonify(ok=False, msg=str(exc)), exc.status
    except ModelError as exc:
        return jsonify(ok=False, msg=str(exc)), 503
    finally:
        _MODEL_SLOT.release()
