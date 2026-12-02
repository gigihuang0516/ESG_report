# -*- coding: utf-8 -*-
"""
03_下載PDF.py

用途：
1. 讀取「公司清單.xlsx」，確認下載公司仍在指定清單內。
2. 讀取 02_篩選報告書.py 產生的 CSV。
3. 優先使用修正版 UUID；沒有有效修正版時使用初次申報 UUID。
4. 檢查回傳內容是否為 PDF，再儲存並產生下載紀錄。
"""

import csv
import re
import time
from pathlib import Path

import requests
from openpyxl import load_workbook


# ============================================================
# A. 使用者設定區：日後主要修改這裡
# ============================================================

BASE_DIR = Path(__file__).resolve().parent
COMPANY_LIST_FILE = BASE_DIR / "公司清單.xlsx"

# 必須與 02 的 YEAR 相同
YEAR = 2025

# 是否優先下載修正版
PREFER_EDIT_VERSION = True

# 每次下載間隔秒數
REQUEST_DELAY_SECONDS = 1

# 連線逾時秒數
TIMEOUT_SECONDS = 120

# 是否覆蓋已存在的 PDF
OVERWRITE_EXISTING = False


# ============================================================
# B. 讀取 Excel 公司清單
# ============================================================

def normalize_cell(value):
    if value is None:
        return ""
    if isinstance(value, bool):
        return ""
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float) and value.is_integer():
        return str(int(value))

    value = str(value).strip().replace("\u3000", "")
    if value.endswith(".0") and value[:-2].isdigit():
        value = value[:-2]
    return value


def load_company_map(file_path):
    if not file_path.exists():
        raise FileNotFoundError(
            f"找不到公司清單：{file_path}\n請將「公司清單.xlsx」放在本 Python 程式所在資料夾。"
        )

    workbook = load_workbook(file_path, read_only=True, data_only=True)
    try:
        if "公司清單" not in workbook.sheetnames:
            raise ValueError("Excel 缺少「公司清單」工作表。")

        worksheet = workbook["公司清單"]
        headers = [normalize_cell(cell.value) for cell in worksheet[1]]

        if "證券代碼" not in headers or "公司名稱" not in headers:
            raise ValueError(
                "Excel 第一列必須包含「證券代碼」及「公司名稱」兩個欄位。"
            )

        code_index = headers.index("證券代碼")
        name_index = headers.index("公司名稱")
        company_map = {}

        for values in worksheet.iter_rows(min_row=2, values_only=True):
            code = normalize_cell(values[code_index] if code_index < len(values) else None)
            name = normalize_cell(values[name_index] if name_index < len(values) else None)
            if code and code not in company_map:
                company_map[code] = name

        if not company_map:
            raise ValueError("公司清單沒有有效證券代碼，請先填入公司資料。")

        return company_map
    finally:
        workbook.close()


# ============================================================
# C. 下載設定與程式本體
# ============================================================

ZERO_UUID = "00000000-0000-0000-0000-000000000000"


def valid_uuid(value):
    value = str(value or "").strip()
    return bool(value) and value.lower() != ZERO_UUID


def safe_filename(value):
    value = re.sub(r'[\\/:*?"<>|]', "_", str(value or "")).strip()
    return value.rstrip(". ") or "未命名公司"


INPUT_CSV = BASE_DIR / "篩選結果" / str(YEAR) / f"{YEAR}_篩選結果.csv"
SAVE_DIR = BASE_DIR / "PDF" / str(YEAR)
SAVE_DIR.mkdir(parents=True, exist_ok=True)
LOG_PATH = SAVE_DIR / "download_log.csv"

FILE_URL = (
    "https://esggenplus.twse.com.tw/"
    "api/api/MopsSustainReport/data/FileStream"
)

company_map = load_company_map(COMPANY_LIST_FILE)

if not INPUT_CSV.exists():
    raise FileNotFoundError(
        f"找不到篩選結果：{INPUT_CSV}\n請先執行 02_篩選報告書.py。"
    )

with INPUT_CSV.open("r", encoding="utf-8-sig", newline="") as file:
    rows = list(csv.DictReader(file))

session = requests.Session()
session.headers.update({
    "User-Agent": "Mozilla/5.0",
    "Referer": (
        "https://esggenplus.twse.com.tw/"
        "inquiry/report?lang=zh-TW"
    )
})

logs = []

for index, row in enumerate(rows, start=1):
    code = normalize_cell(row.get("code", ""))

    if code not in company_map:
        print(f"[{index}/{len(rows)}] 略過：{code} 不在目前 Excel 公司清單內")
        logs.append({
            "公司代號": code,
            "公司名稱": "",
            "年度": row.get("reportYear") or YEAR,
            "版本": "",
            "HTTP狀態碼": "",
            "Content-Type": "",
            "檔案大小(bytes)": 0,
            "結果": "略過：不在 Excel 公司清單內",
            "檔案路徑": ""
        })
        continue

    # 以 Excel 公司名稱為優先，確保檔名及紀錄與輸入清單一致。
    name = company_map.get(code) or normalize_cell(
        row.get("shortName") or row.get("name") or row.get("inputCompanyName")
    )
    report_year = normalize_cell(row.get("reportYear")) or str(YEAR)

    first_id = normalize_cell(row.get("twFirstReportDownloadId"))
    edit_id = normalize_cell(row.get("twEditReportDownloadId"))

    legacy_first = normalize_cell(row.get("legacyFirstPdf"))
    legacy_edit = normalize_cell(row.get("legacyEditPdf"))
    pdf_pattern = r"[A-Za-z0-9_-]+\.pdf"

    if not re.fullmatch(pdf_pattern, legacy_first, re.IGNORECASE):
        legacy_first = ""
    if not re.fullmatch(pdf_pattern, legacy_edit, re.IGNORECASE):
        legacy_edit = ""

    download_url = FILE_URL

    if legacy_first or legacy_edit:
        # ESG 數位平台的歷史報告下載按鈕使用這個網址。
        download_url = "https://mopsov.twse.com.tw/server-java/FileDownLoad"

        if legacy_edit and (PREFER_EDIT_VERSION or not legacy_first):
            legacy_filename = legacy_edit
            version = "修正版"
        else:
            legacy_filename = legacy_first
            version = "初次申報版"

        download_params = {
            "step": 9,
            "filePath": "/home/html/nas/protect/t100/",
            "fileName": legacy_filename,
        }
    elif PREFER_EDIT_VERSION and valid_uuid(edit_id):
        download_params = {"id": edit_id}
        version = "修正版"
    elif valid_uuid(first_id):
        download_params = {"id": first_id}
        version = "初次申報版"
    elif valid_uuid(edit_id):
        download_params = {"id": edit_id}
        version = "修正版（初次版無效）"
    else:
        reason = "略過：沒有有效的中文 PDF 下載資料"
        print(f"[{index}/{len(rows)}] {code} {name}，{reason}")
        logs.append({
            "公司代號": code,
            "公司名稱": name,
            "年度": report_year,
            "版本": "",
            "HTTP狀態碼": "",
            "Content-Type": "",
            "檔案大小(bytes)": 0,
            "結果": reason,
            "檔案路徑": "",
        })
        continue


    filename = safe_filename(f"{code}_{name}_{report_year}.pdf")
    filepath = SAVE_DIR / filename

    if filepath.exists() and not OVERWRITE_EXISTING:
        print(f"[{index}/{len(rows)}] 已存在，略過：{filename}")
        logs.append({
            "公司代號": code,
            "公司名稱": name,
            "年度": report_year,
            "版本": version,
            "HTTP狀態碼": "",
            "Content-Type": "",
            "檔案大小(bytes)": filepath.stat().st_size,
            "結果": "略過：檔案已存在",
            "檔案路徑": str(filepath)
        })
        continue

    print(f"[{index}/{len(rows)}] 下載：{code} {name}（{version}）")

    status_code = ""
    content_type = ""
    file_size = 0
    result_text = ""

    try:
            response = session.get(
                download_url,
                params=download_params,
                timeout=TIMEOUT_SECONDS,
            )
        except requests.exceptions.SSLError:
            # 目前已核對的官方備援來源：台積電 2021 年中文完整版
            if not (code == "2330" and report_year == "2021"
                    and (legacy_first or legacy_edit)):
                raise

            print("    歷史下載站 SSL 連線失敗，改從台積電官網下載。")
            version = "公司官網中文版"
            response = session.get(
                "https://esg.tsmc.com/download/file/"
                "2021_sustainabilityReport/chinese/c-all.pdf",
                timeout=TIMEOUT_SECONDS,
            )
        status_code = response.status_code
        content_type = response.headers.get("Content-Type", "")
        response.raise_for_status()

        content = response.content

        if not content.startswith(b"%PDF-"):
            raise ValueError("回傳內容不是 PDF（缺少 %PDF- 標頭）")

        if len(content) < 1000:
            raise ValueError("檔案大小異常，低於 1,000 bytes")

        filepath.write_bytes(content)
        file_size = len(content)
        result_text = "成功"
        print(f"    成功：{file_size:,} bytes")

    except Exception as exc:
        result_text = f"失敗：{exc}"
        print(f"    {result_text}")

    logs.append({
        "公司代號": code,
        "公司名稱": name,
        "年度": report_year,
        "版本": version,
        "HTTP狀態碼": status_code,
        "Content-Type": content_type,
        "檔案大小(bytes)": file_size,
        "結果": result_text,
        "檔案路徑": str(filepath) if result_text == "成功" else ""
    })

    if REQUEST_DELAY_SECONDS > 0:
        time.sleep(REQUEST_DELAY_SECONDS)

# 每次執行後更新本次下載紀錄
fieldnames = [
    "公司代號", "公司名稱", "年度", "版本", "HTTP狀態碼",
    "Content-Type", "檔案大小(bytes)", "結果", "檔案路徑"
]

with LOG_PATH.open("w", encoding="utf-8-sig", newline="") as file:
    writer = csv.DictWriter(file, fieldnames=fieldnames)
    writer.writeheader()
    writer.writerows(logs)

success_count = sum(1 for item in logs if item["結果"] == "成功")
failed_count = sum(1 for item in logs if item["結果"].startswith("失敗"))
skipped_count = len(logs) - success_count - failed_count

print("\n" + "=" * 65)
print("PDF 下載作業完成（Excel 公司清單模式）")
print("=" * 65)
print(f"篩選結果筆數：{len(rows)}")
print(f"成功：{success_count}")
print(f"失敗：{failed_count}")
print(f"略過：{skipped_count}")
print(f"PDF 儲存位置：{SAVE_DIR}")
print(f"下載紀錄：{LOG_PATH}")
