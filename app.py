import re
from zipfile import ZipFile, ZIP_STORED
import subprocess
import sys
from datetime import datetime
from pathlib import Path

import streamlit as st
from openpyxl import Workbook, load_workbook


BASE_DIR = Path(__file__).resolve().parent
CATALOG_PATH = BASE_DIR / "上市公司名錄.xlsx"


@st.cache_data
def load_company_catalog():
    workbook = load_workbook(CATALOG_PATH, read_only=True, data_only=True)
    try:
        sheet = workbook["上市公司"]
        return list(sheet.iter_rows(min_row=2, max_col=3, values_only=True))
    finally:
        workbook.close()


def prepare_crawler_job(year, selected_codes, companies, sectors):
    timestamp = datetime.now().strftime("%Y-%m-%d_%H%M%S_%f")
    job_dir = BASE_DIR / "執行結果" / f"{year}年" / f"爬蟲_{timestamp}"
    job_dir.mkdir(parents=True)

    for filename in ("02_篩選報告書.py", "03_下載PDF.py"):
        source = (BASE_DIR / filename).read_text(encoding="utf-8-sig")

        source, count = re.subn(
            r"^([ \t]*YEAR[ \t]*=[ \t]*)\d{4}(?=[ \t]*(?:#|$))",
            lambda match: f"{match.group(1)}{year}",
            source,
            flags=re.MULTILINE,
        )

        if count != 1:
            raise ValueError(f"{filename} 找不到唯一的 YEAR 設定。")

        (job_dir / filename).write_text(source, encoding="utf-8")

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "公司清單"
    sheet.append(["證券代碼", "公司名稱", "產業"])

    for code in selected_codes:
        sheet.append([str(code), companies[code], sectors.get(code, "")])

    workbook.save(job_dir / "公司清單.xlsx")
    workbook.close()
    return job_dir

def run_crawler(job_dir, filename, progress, start, end, label):
    log_path = job_dir / f"{Path(filename).stem}_執行紀錄.txt"
    progress.progress(start, text=f"{label}中…")

    with log_path.open("w", encoding="utf-8") as log:
        with subprocess.Popen(
            [sys.executable, "-X", "utf8", "-u", str(job_dir / filename)],
            cwd=job_dir,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            encoding="utf-8",
            errors="replace",
        ) as process:
            for line in process.stdout:
                log.write(line)
                log.flush()

                match = re.match(r"\s*\[(\d+)/(\d+)\]", line)
                if match:
                    current, total = map(int, match.groups())
                    if total:
                        percent = start + (end - start) * (current - 1) // total
                        progress.progress(
                            min(percent, end),
                            text=f"{label}中，第 {current}／{total} 筆",
                        )

            return_code = process.wait()

    if return_code == 0:
        progress.progress(end, text=f"{label}程序已結束")

    return return_code, log_path


st.title("永續報告書爬蟲")
year = st.selectbox("報告年度", list(range(2025, 2014, -1)))

if not CATALOG_PATH.is_file():
    st.error("請把「上市公司名錄.xlsx」放在 app.py 同一個資料夾。")
    st.stop()

catalog = load_company_catalog()
sectors = {
    str(code).strip(): sector
    for code, _, sector in catalog
    if code is not None
}
industries = sorted({sector for _, _, sector in catalog if sector})
industry = st.selectbox("產業", ["全部產業", *industries])

companies = {
    str(code).strip(): name
    for code, name, sector in catalog
    if code is not None and name
    and (industry == "全部產業" or sector == industry)
}

selected_codes = st.multiselect(
    "上市公司",
    options=list(companies),
    format_func=lambda code: f"{code} {companies[code]}",
    key=f"companies-{industry}",
)

if st.button("開始爬蟲", disabled=not selected_codes):
    st.session_state.pop("crawler_job", None)

    try:
        job_dir = prepare_crawler_job(year, selected_codes, companies, sectors)
        st.session_state["crawler_job"] = (job_dir, year)
        progress = st.progress(0, text="準備查詢…")

        query_code, query_log = run_crawler(
            job_dir, "02_篩選報告書.py", progress, 0, 50, "查詢"
        )

        if query_code != 0:
            st.error(f"查詢失敗，請展開下方的查詢紀錄。")
        else:
            download_code, download_log = run_crawler(
                job_dir, "03_下載PDF.py", progress, 50, 100, "下載"
            )

            if download_code != 0:
                st.error(f"下載程序中斷，請查看 {download_log.name}。")
            else:
                st.info("下載程序已結束。各份報告的結果請查看下載紀錄。")

    except (OSError, ValueError) as error:
        st.error(f"準備檔案或執行爬蟲時出錯：{error}")

job = st.session_state.get("crawler_job")
if job is not None:
    job_dir, job_year = job
    pdf_dir = job_dir / "PDF" / str(job_year)
    pdf_files = sorted(pdf_dir.glob("*.pdf"))
    log_path = pdf_dir / "download_log.csv"

    st.caption(f"本次執行資料夾：{job_dir}")

    query_log = job_dir / "02_篩選報告書_執行紀錄.txt"
    if query_log.is_file():
        with st.expander("查看查詢紀錄（02）"):
            st.code(query_log.read_text(encoding="utf-8"))

    if len(pdf_files) >= 2:
        zip_path = job_dir / f"{job_year}_永續報告書.zip"

        if not zip_path.is_file():
            temp_zip = zip_path.with_suffix(".tmp")
            with ZipFile(temp_zip, "w", compression=ZIP_STORED) as archive:
                for pdf in pdf_files:
                    archive.write(pdf, arcname=pdf.name)
            temp_zip.replace(zip_path)

        st.download_button(
            label=f"下載 ZIP（{len(pdf_files)} 份 PDF）",
            data=zip_path.read_bytes(),
            file_name=zip_path.name,
            mime="application/zip",
        )
    elif len(pdf_files) == 1:
        pdf = pdf_files[0]
        st.download_button(
            label=f"下載 {pdf.name}",
            data=pdf.read_bytes(),
            file_name=pdf.name,
            mime="application/pdf",
        )
    elif log_path.is_file():
        st.warning("本次沒有成功下載的 PDF，請查看下載紀錄。")

    if log_path.is_file():
        st.download_button(
            label="下載紀錄 CSV",
            data=log_path.read_bytes(),
            file_name=log_path.name,
            mime="text/csv",
        )
