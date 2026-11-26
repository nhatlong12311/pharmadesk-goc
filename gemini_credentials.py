"""Store PharmaDesk's Gemini key in the current Windows user's credential vault."""

import sys

win32cred = None
if sys.platform == "win32":
    try:
        import win32cred
        from pywintypes import error as WindowsCredentialError
    except ImportError:
        win32cred = None

TARGET = "PharmaDesk-Goc/Gemini"
ERROR_NOT_FOUND = 1168


class CredentialStoreError(Exception):
    pass


def require_vault():
    if win32cred is None:
        raise CredentialStoreError("Chức năng ghi nhớ khóa cần Trình quản lý thông tin xác thực của Windows.")


def read_key():
    require_vault()
    try:
        entry = win32cred.CredRead(TARGET, win32cred.CRED_TYPE_GENERIC)
        return entry["CredentialBlob"].decode("utf-16-le")
    except WindowsCredentialError as exc:
        if exc.winerror == ERROR_NOT_FOUND:
            return ""
        raise CredentialStoreError("Windows chưa cho phép đọc khóa đã lưu. Bạn có thể nhập khóa để dùng trong phiên này.") from exc
    except UnicodeDecodeError as exc:
        raise CredentialStoreError("Không đọc được khóa đã lưu. Hãy lưu lại khóa Gemini.") from exc


def save_key(key):
    require_vault()
    try:
        win32cred.CredWrite({"Type": win32cred.CRED_TYPE_GENERIC, "TargetName": TARGET,
                             "UserName": "Gemini", "CredentialBlob": key,
                             "Persist": win32cred.CRED_PERSIST_LOCAL_MACHINE})
    except WindowsCredentialError as exc:
        raise CredentialStoreError("Windows chưa lưu được khóa. Bạn vẫn có thể dùng khóa trong phiên này.") from exc


def forget_key():
    require_vault()
    try:
        win32cred.CredDelete(TARGET, win32cred.CRED_TYPE_GENERIC)
    except WindowsCredentialError as exc:
        if exc.winerror != ERROR_NOT_FOUND:
            raise CredentialStoreError("Windows chưa xóa được khóa đã lưu. Hãy thử lại.") from exc
