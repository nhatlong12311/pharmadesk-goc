"""Run the published installer and the matching source in a disposable Windows VM."""
import hashlib
import io
import json
import os
from pathlib import Path
import re
import shutil
import statistics
import subprocess
import sys
import tempfile
import time

import requests
from openpyxl import Workbook, load_workbook
from docx import Document
from pypdf import PdfReader

SOURCE = Path(os.environ["PD_SOURCE"]).resolve()
INSTALLED = Path(os.environ["PD_INSTALLED"]).resolve()
LAB = Path(tempfile.mkdtemp(prefix="pd-compare-")).resolve()
API = "http://127.0.0.1:5173"
samples = {"source": [], "exe": []}
features = {}
measurements = {}
errors = {}


def workbook(path, rows):
    book = Workbook()
    for row in rows:
        book.active.append(row)
    book.save(path)
    book.close()


def inputs():
    fixture = LAB / "fixtures"
    fixture.mkdir()
    for number in range(1, 13):
        header = ["STT", "Mã", "Tên thuốc", "ĐVT", "Thực xuất", "Đơn giá", "Thành tiền"]
        rows = [[f"Số PX: PX2600{number:02d}", f"Số PL: K17PL2600{number:02d}"],
                ["Kho nhận: Khoa thử"], ["Ngày 6 Tháng 12 Năm 2026"], header]
        for i in range(1, 51):
            rows.append([i, f"QA{i:03d}", f"Mẫu {i:03d}", "Viên", 2, 10, 20])
        workbook(fixture / f"slip{number:02d}.xlsx", rows)
    for root in (SOURCE, INSTALLED):
        target = root / "RPT"
        target.mkdir(exist_ok=True)
        assert not list(target.glob("*.xlsx"))
        for file in fixture.glob("*.xlsx"):
            shutil.copy2(file, target / file.name)
    workbook(LAB / "abc.xlsx", [
        ["Ma duoc","Ten thuoc","Hoat chat","Ham luong","Quy cach","VEN","DVT","Don gia","So luong","Thanh tien","Phan hang ABC"],
        ["ABCD","Sample A","Active","10mg","Hop","N","Vien",100,1,100,"A"],
        ["EFGH","Sample B","Active","10mg","Hop","V","Vien",100,1,100,"A"]])
    rules = json.loads((SOURCE / "TUONG_TAC/Quy_tac_tuong_tac.json").read_text(encoding="utf-8"))
    a,b = rules["pairs"][0][:2]
    workbook(LAB / "ttt.xlsx", [["MaBN","ngaychidinh","mahoatchat","Khoa trai"]] +
             [["SYN01","2026-12-01",rules["drugs"][drug]["codes"][0],"Nội"] for drug in (a,b)])


def api(session, route, **kwargs):
    method = "POST" if "json" in kwargs or "files" in kwargs else "GET"
    r = session.request(method, API + route, timeout=120, **kwargs)
    r.raise_for_status()
    obj = r.json()
    if isinstance(obj, dict) and obj.get("ok") is False:
        raise RuntimeError(str(obj.get("msg") or obj.get("log"))[-500:])
    return obj


def measure(session, key, route, **kwargs):
    start = time.perf_counter()
    data = api(session, route, **kwargs)
    return data, round(time.perf_counter() - start, 4)


def record(mode, name, func):
    begin = time.perf_counter()
    try:
        data = func()
        features.setdefault(mode, {})[name] = hashlib.sha256(json.dumps(data, sort_keys=True, ensure_ascii=True).encode()).hexdigest()
        measurements.setdefault(mode, {})[name] = round(time.perf_counter() - begin, 3)
    except Exception as exc:
        errors.setdefault(mode, {})[name] = repr(exc)[:520]
        print("FEATURE_ERROR", mode, name, repr(exc)[:520], flush=True)


def feature_checks(mode, session):
    def adr():
        result = api(session, "/api/adr/generate", json={"ten_bn":"Fixture QA","mo_ta":"Synthetic test"})
        files = []
        for ext in ("pdf","docx"):
            resp = session.get(API+"/api/adr/download", params={"name":result[ext]}, timeout=30)
            resp.raise_for_status()
            buffer = io.BytesIO(resp.content)
            files.append(len(PdfReader(buffer).pages) if ext == "pdf" else len(Document(buffer).tables))
        assert all(files), files
        return files
    def doc_report(prefix, field, path):
        with path.open("rb") as stream:
            res = api(session, f"/api/{prefix}/generate", files={field:(path.name,stream)},
                      data={"opts":json.dumps({"month":12,"year":2026,"mode":"file"})})
        resp = session.get(API+f"/api/{prefix}/download", params={"name":res["name"]}, timeout=30)
        resp.raise_for_status()
        doc = Document(io.BytesIO(resp.content))
        assert len(doc.tables) > 0
        return [res["summary"],[p.text for p in doc.paragraphs],[[[c.text for c in row.cells] for row in t.rows] for t in doc.tables]]
    def catalog():
        found = api(session,"/api/catalog/drugs", params={"q":"natri"})
        item = found["items"][0]
        code = item["code"]
        updated = api(session,"/api/catalog/drugs", json={"revision":found["revision"],"code":code,"name":"QA display name","group":item["group"]})
        assert updated["changed"]
        checked = api(session,"/api/catalog/drugs",params={"q":code})
        assert any(x["name"] == "QA display name" for x in checked["items"])
        return code
    def draft():
        result = api(session,"/api/adr/draft",json={"data":{"ten_bn":"QA draft"}})
        return api(session,"/api/adr/draft",params={"name":result["name"]})["data"]
    record(mode,"ABC/VEN DOCX",lambda:doc_report("abc","cur",LAB/"abc.xlsx"))
    record(mode,"Interactions DOCX",lambda:doc_report("ttt","file",LAB/"ttt.xlsx"))
    record(mode,"ADR PDF and DOCX",adr)
    record(mode,"ADR draft",draft)
    record(mode,"TDM calculation",lambda:api(session,"/api/tdm/vanco/empiric",json={"age":60,"weight":70,"height":170,"scr":1}))
    record(mode,"Offline assistant",lambda:api(session,"/api/assistant/chat",json={"question":"Số PL và PX hiển thị thế nào?"})["answer"])
    record(mode,"Edit and read back catalog",catalog)
    if mode == "exe":
        # This simulated member profile has neither a GitHub login nor a token.
        begin = time.perf_counter()
        res = session.post(API+"/api/updates/check",json={},timeout=30)
        print("UPDATE_CHECK",res.status_code,round(time.perf_counter()-begin,3),res.json(),flush=True)


def one(mode, index):
    root = SOURCE if mode == "source" else INSTALLED
    env = {**os.environ,"LOCALAPPDATA":str(LAB/mode),"PYTHONUTF8":"1"}
    cmd = [sys.executable, str(root/"start_pharmadesk.py")] if mode=="source" else [str(root/"PharmaDesk.exe")]
    session = requests.Session()
    session.trust_env = False
    start = time.perf_counter()
    p = subprocess.Popen(cmd,cwd=root,env=env)
    try:
        while True:
            if p.poll() is not None or time.perf_counter() - start > 60:
                raise RuntimeError("Process never became ready: "+str(p.poll()))
            try:
                page = session.get(API+"/",timeout=.45)
                page.raise_for_status()
                break
            except requests.RequestException:
                time.sleep(.025)
        ready = round(time.perf_counter()-start,4)
        session.headers["X-PharmaDesk-Token"] = re.search("sessionToken='([^']+)'",page.text).group(1)
        version = api(session,"/api/version")
        assert version["windows_updates"] == (mode=="exe"), version
        assert mode=="source" or version["v"]=="V4.2.4", version
        assert len(api(session,"/api/slips")["xls"])==12
        result, first = measure(session,"first","/api/slips/run",json={"excelOnly":True})
        result2, repeat = measure(session,"repeat","/api/slips/run",json={"excelOnly":True})
        assert all(v["report"]["items"]==result["report"]["items"] for v in (result,result2))
        items = result["report"]["items"]
        assert len(items)==50 and all(x["qty"]==120 and x["amount"]==240 for x in items), items[:2]
        download = session.get(API+"/api/download",timeout=30)
        download.raise_for_status()
        book = load_workbook(io.BytesIO(download.content),read_only=True,data_only=True)
        content = list(book["In"].values)
        book.close()
        assert len(content) >= 53
        digest = hashlib.sha256(repr((items,content)).encode()).hexdigest()
        sample = {"ready":ready,"first_merge":first,"repeat_merge":repeat,"digest":digest}
        samples[mode].append(sample)
        print("SAMPLE",mode,index,json.dumps(sample),flush=True)
        if index == 5:
            feature_checks(mode,session)
    finally:
        try:
            if p.poll() is None and "X-PharmaDesk-Token" in session.headers:
                session.post(API+"/api/quit",timeout=2)
                p.wait(timeout=5)
        finally:
            if p.poll() is None:
                p.kill()
                p.wait(timeout=10)
            session.close()


if __name__ == "__main__":
    inputs()
    for i in range(6):
        for mode in (("source","exe") if i%2==0 else ("exe","source")):
            one(mode,i)
    assert len(set(s["digest"] for group in samples.values() for s in group)) == 1
    for mode in samples:
        print("MEDIANS",mode,json.dumps({k:statistics.median(s[k] for s in samples[mode]) for k in ("ready","first_merge","repeat_merge")}))
    print("FEATURES",json.dumps({k:features["exe"].get(k)==v for k,v in features["source"].items()}))
    print("FEATURE_SECONDS",json.dumps(measurements))
    print("ERRORS",json.dumps(errors))
    assert not errors and features["source"]==features["exe"]
