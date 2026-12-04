# -*- coding: utf-8 -*-
"""
02_篩選報告書.py

用途：
1. 讀取同資料夾內的「公司清單.xlsx」。
2. 逐家公司向新版 ESG 平台 API 查詢指定年度的永續報告書資料。
3. 依產業、公司名稱關鍵字及有效下載 UUID 篩選。
4. 輸出篩選結果 CSV 與逐家公司查詢紀錄 CSV，供 03_下載PDF.py 使用。

注意：本程式已整合原本 01_查詢報告書.py 的查詢工作，因此不需要再執行 01。
"""

import csv
import os
from sources import official_pdf
import re
import time
from pathlib import Path

import requests
from openpyxl import load_workbook


# ============================================================
# A. 使用者設定區：日後主要修改這裡
# ============================================================

# 程式與 Excel 所在資料夾；不需要手動修改成 C 槽或 D 槽路徑
BASE_DIR = Path(os.environ.get("ESG_JOB_DIR", Path(__file__).resolve().parent))
COMPANY_LIST_FILE = BASE_DIR / "公司清單.xlsx"

# 查詢年度：一次查詢一個年度
YEAR = int(os.environ.get("ESG_YEAR", "2025"))

# 市場類別：0 為先前測試使用的設定；其他市場代碼請先驗證
MARKET_TYPE = 0

# 每查詢一家公司後暫停秒數
REQUEST_DELAY_SECONDS = 0.5

# API 連線逾時秒數
TIMEOUT_SECONDS = 120

# 產業篩選：[] 代表不限產業
TARGET_INDUSTRIES = []
# 例如：TARGET_INDUSTRIES = ["半導體業", "電腦及週邊設備業"]

# 公司名稱關鍵字：[] 代表不限名稱
NAME_KEYWORDS = []
# 例如：NAME_KEYWORDS = ["台積電", "聯發科"]

# True：只保留至少有一個有效下載 UUID 的報告書
ONLY_DOWNLOADABLE = True

# API 網址
API_URL = "https://esggenplus.twse.com.tw/api/api/MopsSustainReport/data"

# 輸出資料夾
OUTPUT_FOLDER_NAME = "篩選結果"


# ============================================================
# B. 共用函式
# ============================================================

ZERO_UUID = "00000000-0000-0000-0000-000000000000"
UUID_PATTERN = re.compile(
    r"^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$"
)


def normalize_cell(value):
    """將 Excel/API 欄位轉成乾淨字串，避免出現 1101.0。"""
    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float) and value.is_integer():
        return str(int(value))

    value = str(value).strip().replace("\u3000", "")
    if value.endswith(".0") and value[:-2].isdigit():
        value = value[:-2]
    return value


def has_valid_uuid(value):
    value = normalize_cell(value)
    return bool(UUID_PATTERN.fullmatch(value)) and value.lower() != ZERO_UUID


def load_company_list(file_path):
    """讀取 Excel 公司清單，依證券代碼去除重複資料。"""
    if not file_path.exists():
        raise FileNotFoundError(
            f"找不到公司清單：{file_path}\n"
            "請將「公司清單.xlsx」放在本 Python 程式所在資料夾。"
        )

    workbook = load_workbook(file_path, read_only=True, data_only=True)
    try:
        if "公司清單" not in workbook.sheetnames:
            raise ValueError("Excel 找不到「公司清單」工作表。")

        worksheet = workbook["公司清單"]
        headers = [normalize_cell(cell.value) for cell in worksheet[1]]
        required = ["證券代碼", "公司名稱"]
        missing = [column for column in required if column not in headers]
        if missing:
            raise ValueError(
                f"Excel 缺少必要欄位：{', '.join(missing)}。\n"
                "第一列必須包含「證券代碼」及「公司名稱」。"
            )

        code_index = headers.index("證券代碼")
        name_index = headers.index("公司名稱")
        sector_index = headers.index("產業") if "產業" in headers else None
        companies = []
        seen_codes = set()

        for row_number, values in enumerate(
            worksheet.iter_rows(min_row=2, values_only=True), start=2
        ):
            code = normalize_cell(values[code_index] if code_index < len(values) else None)
            name = normalize_cell(values[name_index] if name_index < len(values) else None)
            if not code:
                continue
            if code in seen_codes:
                print(f"提醒：Excel 第 {row_number} 列的證券代碼 {code} 重複，已略過。")
                continue
            seen_codes.add(code)
            sector = (
                normalize_cell(values[sector_index])
                if sector_index is not None and sector_index < len(values)
                else ""
            )
            companies.append({"code": code, "name": name, "sector": sector})

        if not companies:
            raise ValueError(
                "公司清單沒有有效資料。請在「公司清單」工作表第 2 列開始填入證券代碼。"
            )
        return companies
    finally:
        workbook.close()


def row_company_name(row, excel_name):
    return (
        normalize_cell(row.get("shortName"))
        or normalize_cell(row.get("name"))
        or normalize_cell(excel_name)
    )


# ============================================================
# C. 執行查詢及篩選
# ============================================================

OUTPUT_DIR = BASE_DIR / OUTPUT_FOLDER_NAME / str(YEAR)
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
OUTPUT_CSV = OUTPUT_DIR / f"{YEAR}_篩選結果.csv"
LOG_CSV = OUTPUT_DIR / f"{YEAR}_查詢紀錄.csv"

companies = load_company_list(COMPANY_LIST_FILE)

session = requests.Session()
session.headers.update({
    "Content-Type": "application/json",
    "User-Agent": "Mozilla/5.0",
    "Origin": "https://esggenplus.twse.com.tw",
    "Referer": "https://esggenplus.twse.com.tw/inquiry/report?lang=zh-TW",
})

all_rows = []
query_logs = []

print("=" * 68)
print("ESG 永續報告書查詢與篩選（兩支程式精簡版）")
print("=" * 68)
print(f"查詢年度：{YEAR}")
print(f"公司清單：{COMPANY_LIST_FILE}")
print(f"公司數量：{len(companies)}")
print("查詢方式：逐家公司呼叫 API")
print("-" * 68)

for index, company in enumerate(companies, start=1):
    code = company["code"]
    excel_name = company["name"]
    print(f"[{index}/{len(companies)}] 查詢：{code} {excel_name}")

    # 使用已驗證的單一公司查詢 payload，不假設 API 支援批次查詢。
    payload = {
        "marketType": MARKET_TYPE,
        "year": YEAR,
        "industryNameList": [],
        "companyCodeList": [code],
        "industryName": "all",
        "companyCode": code,
    }

    status_code = ""
    api_count = ""
    api_success = False
    returned_count = 0
    message = ""
    query_status = ""

    try:
        try:
            response = session.post(API_URL, json=payload, timeout=TIMEOUT_SECONDS)
            status_code = response.status_code
            response.raise_for_status()
            result = response.json()
            if not isinstance(result, dict) or not result.get("success"):
                raise ValueError("新版 API 未回傳成功結果")
        except (ValueError, requests.RequestException) as exc:
            print(f"    新版查詢失敗，改查歷史來源：{exc}")
            result = {"success": True, "data": []}

        records = result.get("data")

        if result.get("success") and (records is None or isinstance(records, list)):
            records = list(records or [])
            has_chinese_pdf = any(
                isinstance(row, dict)
                and (
                    has_valid_uuid(row.get("twFirstReportDownloadId"))
                    or has_valid_uuid(row.get("twEditReportDownloadId"))
                )
                for row in records
            )

            if not has_chinese_pdf:
                old_payload = dict(payload)
                sector = company["sector"]
                if sector:
                    old_payload["industryName"] = sector
                    old_payload["industryNameList"] = [sector]

                old_records = []
                attempts = [old_payload, payload] if sector else [payload]
                for attempt in attempts:
                    response = session.post(f"{API_URL}/old", json=attempt, timeout=TIMEOUT_SECONDS)
                    status_code = response.status_code
                    response.raise_for_status()
                    try:
                        old_result = response.json()
                    except ValueError as exc:
                        raise RuntimeError("歷史查詢站回傳網頁或其他非 JSON 內容") from exc
                    if not old_result.get("success"):
                        raise RuntimeError(f"歷史查詢失敗：{old_result.get('message', '')}")
                    old_records = old_result.get("data") or []
                    if not isinstance(old_records, list):
                        raise RuntimeError("歷史 API 的 data 欄位不是清單。")
                    if old_records:
                        break

                pdf_pattern = re.compile(r"[^/\\\x00-\x1f]+\.pdf", re.IGNORECASE)
                for item in old_records:
                    if not isinstance(item, dict):
                        continue
                    item = {str(k).lower(): v for k, v in item.items()}
                    if normalize_cell(item.get("company_id")) != code:
                        continue

                    first_pdf = normalize_cell(item.get("file_name"))
                    edit_pdf = normalize_cell(item.get("file_name2"))
                    records.append({
                        "shortName": normalize_cell(item.get("company_abbr_name")),
                        "sector": normalize_cell(item.get("name")),
                        "legacyFirstPdf": first_pdf if pdf_pattern.fullmatch(first_pdf) else "",
                        "legacyEditPdf": edit_pdf if pdf_pattern.fullmatch(edit_pdf) else "",
                    })

                print(f"    歷史 API /old 回傳 {len(old_records)} 筆")
                result = {**result, "data": records, "count": len(records)}

        api_success = bool(result.get("success", False))
        message = str(result.get("message", "") or "")
        api_count = result.get("count", "")

        if not api_success:
            query_status = "API 回傳失敗"
            if not message:
                message = "API success 欄位不是 True"
            print(f"    {query_status}：{message}")
        else:
            data = result.get("data") or []
            if not isinstance(data, list):
                raise RuntimeError("API 的 data 欄位不是清單。")

            returned_count = len(data)
            for item in data:
                if not isinstance(item, dict):
                    continue
                row = dict(item)
                # 單家公司請求的代碼以 Excel 輸入值為準，避免 API 欄位格式不一致。
                if normalize_cell(row.get("code")) not in ("", code):
                    continue
                row["code"] = code
                row["inputCompanyName"] = excel_name
                row["reportYear"] = str(YEAR)
                all_rows.append(row)

            query_status = "成功（有資料）" if returned_count else "成功（無資料）"
            print(f"    {query_status}，API data 回傳 {returned_count} 筆")

    except Exception as exc:
        query_status = "查詢錯誤"
        message = str(exc)
        print(f"    {query_status}：{message}")

    backup = official_pdf(code, YEAR)
    has_source = any(
        r.get("code") == code and (r.get("legacyFirstPdf") or r.get("legacyEditPdf")
        or has_valid_uuid(r.get("twFirstReportDownloadId")) or has_valid_uuid(r.get("twEditReportDownloadId")))
        for r in all_rows
    )
    if backup and not has_source:
        all_rows.append({"code": code, "reportYear": str(YEAR), "sector": company["sector"],
                         "inputCompanyName": excel_name, "officialPdf": backup})
        print("    已找到同公司、同年度的公司官網中文版")
    query_logs.append({
        "證券代碼": code,
        "Excel公司名稱": excel_name,
        "HTTP狀態碼": status_code,
        "API成功": "是" if api_success else "否",
        "API count": api_count,
        "實際回傳筆數": returned_count,
        "查詢結果": query_status,
        "訊息": message,
    })

    if index < len(companies) and REQUEST_DELAY_SECONDS > 0:
        time.sleep(REQUEST_DELAY_SECONDS)

# 只在所有公司都查詢失敗時停止；仍保留空白結果 CSV 與查詢紀錄供檢查。
successful_queries = sum(1 for item in query_logs if item["API成功"] == "是")
failed_queries = len(query_logs) - successful_queries

selected = []
excluded_no_uuid = 0
excluded_industry = 0
excluded_name = 0

for row in all_rows:
    name = row_company_name(row, row.get("inputCompanyName", ""))
    sector = normalize_cell(row.get("sector"))
    first_id = row.get("twFirstReportDownloadId", "")
    edit_id = row.get("twEditReportDownloadId", "")

    if TARGET_INDUSTRIES and sector not in TARGET_INDUSTRIES:
        excluded_industry += 1
        continue

    if NAME_KEYWORDS and not any(keyword in name for keyword in NAME_KEYWORDS):
        excluded_name += 1
        continue

    if ONLY_DOWNLOADABLE and not (
        has_valid_uuid(first_id)
        or has_valid_uuid(edit_id)
        or row.get("officialPdf")
        or row.get("legacyFirstPdf")
        or row.get("legacyEditPdf")
    ):
        excluded_no_uuid += 1
        continue

    row["inputCompanyName"] = normalize_cell(row.get("inputCompanyName"))
    row["reportYear"] = str(YEAR)
    selected.append(row)

# 建立 CSV 欄位；即使沒有查到資料，也會產生含欄名的空結果檔。
fieldnames = []
for row in all_rows:
    for key in row:
        if key not in fieldnames:
            fieldnames.append(key)
for key in ["code", "inputCompanyName", "reportYear", "shortName", "name", "sector",
            "twFirstReportDownloadId", "twEditReportDownloadId",
            "legacyFirstPdf", "legacyEditPdf"]:
    if key not in fieldnames:
        fieldnames.append(key)

with OUTPUT_CSV.open("w", encoding="utf-8-sig", newline="") as file:
    writer = csv.DictWriter(file, fieldnames=fieldnames, extrasaction="ignore")
    writer.writeheader()
    writer.writerows(selected)

log_fields = [
    "證券代碼", "Excel公司名稱", "HTTP狀態碼", "API成功", "API count",
    "實際回傳筆數", "查詢結果", "訊息"
]
with LOG_CSV.open("w", encoding="utf-8-sig", newline="") as file:
    writer = csv.DictWriter(file, fieldnames=log_fields)
    writer.writeheader()
    writer.writerows(query_logs)

print("\n" + "=" * 68)
print("查詢與篩選完成")
print("=" * 68)
print(f"Excel 公司數量：{len(companies)}")
print(f"API 查詢成功公司數：{successful_queries}")
print(f"API 查詢失敗公司數：{failed_queries}")
print(f"查得資料筆數（含公司官網備援）：{len(all_rows)}")
print(f"產業條件排除：{excluded_industry}")
print(f"名稱條件排除：{excluded_name}")
print(f"無有效中文下載資料排除：{excluded_no_uuid}")
print(f"篩選後筆數：{len(selected)}")
print(f"篩選結果：{OUTPUT_CSV}")
print(f"查詢紀錄：{LOG_CSV}")

if failed_queries == len(companies) and not selected:
    raise RuntimeError(
        "所有公司的 API 查詢都失敗。請先檢查網路、API 狀態及查詢紀錄 CSV。"
    )