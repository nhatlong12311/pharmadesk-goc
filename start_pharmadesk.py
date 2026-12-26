import importlib.util
import subprocess
import sys
from pathlib import Path
import runpy

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

required = {
    "flask": "flask",
    "cryptography": "cryptography",
    "pandas": "pandas",
    "openpyxl": "openpyxl",
    "xlrd": "xlrd",
    "docx": "python-docx",
    "pypdf": "pypdf",
    "reportlab": "reportlab",
    "PIL": "Pillow",
}
if sys.platform == "win32":
    required["win32cred"] = "pywin32"

missing = [package for module, package in required.items()
           if importlib.util.find_spec(module) is None]

if missing:
    print("Dang cai thu vien con thieu:", ", ".join(missing))
    result = subprocess.run([sys.executable, "-m", "pip", "install", "-r", str(ROOT / "requirements.txt")])
    if result.returncode == 0:
        # pywin32 adds its modules through a .pth file at interpreter startup.
        raise SystemExit(subprocess.call([sys.executable, str(ROOT / "app.py"), *sys.argv[1:]]))
    if missing == ["pywin32"]:
        print("Chua cai duoc thu vien ghi nho khoa Gemini. Ban van co the dung khoa trong phien nay.")
    else:
        print("Cai thu vien that bai. Kiem tra ket noi Internet/quyen cai dat.")
        input("Nhan Enter de dong...")
        raise SystemExit(result.returncode)

runpy.run_path(str(ROOT / "app.py"), run_name="__main__")
