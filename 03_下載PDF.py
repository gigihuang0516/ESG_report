"""下載 02 選定的中文報告。終端機與網頁執行相同流程。"""
import csv
import os
import re
import shutil
import subprocess
import time
from pathlib import Path
from urllib.parse import urlencode

import requests
from openpyxl import load_workbook

from sources import official_pdf

ROOT = Path(os.environ.get("ESG_JOB_DIR", Path(__file__).resolve().parent))
YEAR = int(os.environ.get("ESG_YEAR", "2025"))
API = "https://esggenplus.twse.com.tw/api/api/MopsSustainReport/data/FileStream"
OLD = "https://mopsov.twse.com.tw/server-java/FileDownLoad"
FIELDS = ["公司代號", "公司名稱", "年度", "版本", "來源", "HTTP狀態碼", "Content-Type",
          "檔案大小(bytes)", "結果", "檔案路徑"]


def check_pdf(path):
    if path.stat().st_size < 1000:
        raise ValueError("檔案太小")
    with path.open("rb") as f:
        if f.read(5) != b"%PDF-":
            raise ValueError("網站未提供 PDF")
        f.seek(max(0, path.stat().st_size - 4096))
        if b"%%EOF" not in f.read():
            raise ValueError("PDF 結尾不完整")


def candidates(row):
    url = official_pdf(row["code"], YEAR)
    prefer_company = YEAR == 2017 and row["code"] in {"2330", "2337"} and not row.get("legacyEditPdf") and not row.get("twEditReportDownloadId", "").strip("0-")
    if url and prefer_company:
        yield url, "公司官網中文版", "公司官網"
    for key, version in (("twEditReportDownloadId", "修正版"), ("legacyEditPdf", "修正版"),
                         ("twFirstReportDownloadId", "初次申報版"), ("legacyFirstPdf", "初次申報版")):
        value = (row.get(key) or "").strip()
        if key.startswith("legacy"):
            if re.fullmatch(r"[^/\\\x00-\x1f]+\.pdf", value, re.I):
                params = {"step": 9, "filePath": "/home/html/nas/protect/t100/", "fileName": value}
                yield OLD + "?" + urlencode(params), version, "歷史申報站"
        elif re.fullmatch(r"[0-9a-fA-F-]{36}", value) and value.replace("-", "").strip("0"):
            yield API + "?" + urlencode({"id": value}), version, "ESG 平台"
    if url and not prefer_company:
        yield url, "公司官網中文版", "公司官網"


def fetch(url, path, source):
    print(f"狀態：正在連線至{source}", flush=True)
    try:
        with requests.get(url, stream=True, timeout=(15, 120),
                          headers={"User-Agent": "Mozilla/5.0"} if source == "公司官網" else {"User-Agent": "Mozilla/5.0", "Referer": "https://esggenplus.twse.com.tw/"}) as r:
            r.raise_for_status()
            with path.open("wb") as f:
                last = 0.0
                for block in r.iter_content(128 * 1024):
                    f.write(block)
                    if time.monotonic() - last >= 2:
                        print(f"狀態：{source}已收到 {f.tell()/1_000_000:.1f} MB", flush=True)
                        last = time.monotonic()
            check_pdf(path)
            return r.status_code, r.headers.get("Content-Type", "")
    except requests.exceptions.SSLError:
        if source != "歷史申報站" or not shutil.which("curl"):
            raise
        print("    歷史站 TLS 握手失敗，使用 curl 和 TLS 1.2 重試同一份 PDF。", flush=True)
        with subprocess.Popen(
            ["curl", "--fail", "--location", "--silent", "--show-error", "--tlsv1.2",
             "--tls-max", "1.2", "--connect-timeout", "15", "--speed-limit", "1", "--speed-time", "120",
             "--output", str(path), "--write-out", "%{http_code}\t%{content_type}", url],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True) as result:
            while True:
                try:
                    output, error = result.communicate(timeout=3)
                    break
                except subprocess.TimeoutExpired:
                    size = path.stat().st_size if path.exists() else 0
                    print(f"狀態：歷史申報站已收到 {size/1_000_000:.1f} MB", flush=True)
            if result.returncode:
                raise RuntimeError(error.strip())
        check_pdf(path)
        return output.split("\t", 1)


def main():
    book = load_workbook(ROOT / "公司清單.xlsx", read_only=True, data_only=True)
    try:
        values = book["公司清單"].values
        headers = next(values)
        companies = {str(r[headers.index("證券代碼")]).strip(): r[headers.index("公司名稱")] for r in values}
    finally:
        book.close()
    folder = ROOT / "PDF" / str(YEAR)
    folder.mkdir(exist_ok=True, parents=True)
    with (ROOT / "篩選結果" / str(YEAR) / f"{YEAR}_篩選結果.csv").open(encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))
    with (folder / "download_log.csv").open("w", newline="", encoding="utf-8-sig") as log:
        writer = csv.DictWriter(log, FIELDS)
        writer.writeheader()
        for index, row in enumerate(rows, 1):
            code = row["code"]
            name = companies.get(code, "")
            record = {"公司代號": code, "公司名稱": name, "年度": YEAR, "檔案大小(bytes)": 0}
            print(f"[{index}/{len(rows)}] 下載：{code} {name}", flush=True)
            filename = re.sub(r'[\\/:*?"<>|]', "_", f"{code}_{name}_{YEAR}.pdf")
            path = folder / filename
            temp = path.with_suffix(".part")
            try:
                if code not in companies or row["reportYear"] != str(YEAR):
                    record["結果"] = "略過：公司或年度不符"
                elif path.exists():
                    check_pdf(path)
                    record.update({"結果": "略過：檔案已存在", "檔案路徑": str(path), "檔案大小(bytes)": path.stat().st_size})
                else:
                    errors = []
                    for url, version, source in candidates(row):
                        try:
                            status, mime = fetch(url, temp, source)
                        except (requests.RequestException, ValueError, RuntimeError) as exc:
                            errors.append(f"{source}（{version}）：{exc}")
                            print("    " + errors[-1], flush=True)
                            continue
                        temp.replace(path)
                        record.update({"來源": source, "版本": version, "HTTP狀態碼": status,
                                       "Content-Type": mime, "檔案大小(bytes)": path.stat().st_size,
                                       "結果": "成功", "檔案路徑": str(path)})
                        break
                    else:
                        raise ValueError(" / ".join(errors) or "沒有有效下載資料")
            except (OSError, ValueError) as exc:
                record["結果"] = f"失敗：{exc}"
            finally:
                temp.unlink(missing_ok=True)
            print("    " + record["結果"], flush=True)
            writer.writerow(record)
            log.flush()
            if index < len(rows):
                time.sleep(1)


if __name__ == "__main__":
    main()
