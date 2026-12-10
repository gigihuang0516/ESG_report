import csv
import os
import re
import subprocess
import sys
import tempfile
from pathlib import Path
from zipfile import ZipFile

import streamlit as st
from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parent


@st.cache_data
def catalog():
    book = load_workbook(ROOT / "上市公司名錄.xlsx", read_only=True, data_only=True)
    try:
        return list(book["上市公司"].iter_rows(min_row=2, max_col=3, values_only=True))
    finally:
        book.close()


def read_upload(upload, catalog_rows):
    upload.seek(0)
    book = load_workbook(upload, read_only=True, data_only=True)
    known = {str(code): (name, sector) for code, name, sector in catalog_rows}
    try:
        sheet = book["公司清單"] if "公司清單" in book.sheetnames else book.worksheets[0]
        values = sheet.values
        headers = [str(h or "").strip() for h in next(values, ())]
        code_field = next((h for h in ("證券代碼", "公司代號", "證券代號", "股票代號") if h in headers), None)
        if not code_field:
            raise ValueError(f"工作表「{sheet.title}」第一列需要有「證券代碼」欄。")
        selected = {}
        for cells in values:
            row = dict(zip(headers, cells))
            code = str(row.get(code_field) or "").strip()
            code = re.sub(r"^(\d+)\.0$", r"\1", code)
            if not code or code in selected:
                continue
            name, sector = known.get(code, ("", ""))
            selected[code] = (code, str(row.get("公司名稱") or name or code).strip(),
                              str(row.get("產業") or sector or "").strip())
        if not selected:
            raise ValueError("清單裡沒有公司代碼，請從第二列開始填寫。")
        return list(selected.values())
    finally:
        book.close()


def run_step(script, job, year, bar, start, end):
    label = f"{year} 年｜" + script.split("_", 1)[1][:-3]
    bar.progress(start, text=label)
    env = dict(os.environ, ESG_JOB_DIR=str(job), ESG_YEAR=str(year), PYTHONIOENCODING="utf-8")
    with (job / f"{year}_{script}.txt").open("w", encoding="utf-8") as log:
        with subprocess.Popen([sys.executable, "-u", str(ROOT / script)], cwd=job, env=env,
                              stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True,
                              encoding="utf-8", errors="replace") as proc:
            percent = start
            company = label
            for line in proc.stdout:
                log.write(line)
                log.flush()
                match = re.match(r"\[(\d+)/(\d+)\]", line)
                if match:
                    i, n = map(int, match.groups())
                    percent = start + (end-start)*(i-1)//max(1,n)
                    company = f"{year} 年｜{line.strip()}"
                    bar.progress(percent, text=company)
                elif line.startswith("狀態："):
                    bar.progress(percent, text=company + "｜" + line.strip()[3:])
            code = proc.wait()
    if code == 0:
        bar.progress(end, text=label + "完成")
    return code


st.title("永續報告書爬蟲")
years = st.multiselect("報告年度（可複選）", list(range(2025, 2014, -1)), default=[2025])
rows = catalog()
mode = st.radio("公司清單來源", ["從內建名錄選擇", "上傳自己的 Excel"], horizontal=True)
selected = []
if mode == "從內建名錄選擇":
    industry = st.selectbox("產業", ["全部產業", *sorted({r[2] for r in rows})])
    options = {r[0]: r for r in rows if industry == "全部產業" or industry == r[2]}
    codes = st.multiselect("上市公司", list(options),
                           format_func=lambda c: f"{c} {options[c][1]}", key=industry)
    selected = [options[c] for c in codes]
else:
    upload = st.file_uploader("上傳公司清單（.xlsx）", type=["xlsx"],
                              help="第一列填證券代碼，亦可使用公司代號。公司名稱與產業可由內建名錄補入。")
    if upload is not None:
        try:
            selected = read_upload(upload, rows)
        except Exception as exc:
            st.error(f"無法讀取這份 Excel：{exc}")
        if selected:
            st.caption(f"將查詢 {len(selected)} 家公司（已依代碼去重）")
            with st.expander("查看本次公司清單"):
                st.dataframe([dict(zip(("證券代碼", "公司名稱", "產業"), r)) for r in selected])

scripts = ("02_篩選報告書.py", "03_下載PDF.py")
if years and selected:
    st.caption(f"{len(years)} 個年度 × {len(selected)} 家公司，共 {len(years)*len(selected)} 筆查詢")
if st.button("開始爬蟲", disabled=not selected or not years):
    workspace = tempfile.TemporaryDirectory(prefix="esg_")
    st.session_state.job = (workspace, tuple(years))
    job = Path(workspace.name)
    book = Workbook()
    sheet = book.active
    sheet.title = "公司清單"
    sheet.append(["證券代碼", "公司名稱", "產業"])
    for row in selected:
        sheet.append(row)
    book.save(job / "公司清單.xlsx")
    book.close()
    bar = st.progress(0)
    for i, year in enumerate(years):
        start = i * 100 // len(years)
        middle = (i * 100 + 45) // len(years)
        end = (i + 1) * 100 // len(years)
        if run_step(scripts[0], job, year, bar, start, middle) == 0:
            run_step(scripts[1], job, year, bar, middle, end)
    bar.progress(100, text="各年度處理完畢")

if "job" in st.session_state:
    workspace, run_years = st.session_state.job
    job = Path(workspace.name)
    label = "、".join(map(str, run_years))
    st.subheader(f"{label} 年下載結果")
    pdfs = []
    results = []
    for year in run_years:
        folder = job / "PDF" / str(year)
        files = sorted(folder.glob("*.pdf"))
        pdfs.extend(files)
        st.caption(f"{year} 年取得 {len(files)} 份 PDF")
        log = folder / "download_log.csv"
        if log.exists():
            with log.open(encoding="utf-8-sig") as f:
                results.extend(csv.DictReader(f))
    if len(pdfs) == 1:
        pdf = pdfs[0]
        st.download_button("下載 " + pdf.name, pdf.read_bytes(), pdf.name, "application/pdf")
    elif pdfs:
        archive = job / f"{label}_永續報告書.zip"
        if not archive.exists():
            temp = archive.with_suffix(".tmp")
            with ZipFile(temp, "w") as z:
                for pdf in pdfs:
                    name = f"{pdf.parent.name}/{pdf.name}" if len(run_years) > 1 else pdf.name
                    z.write(pdf, name)
            temp.replace(archive)
        st.download_button(f"下載全部 PDF（ZIP，共 {len(pdfs)} 份）", archive.read_bytes(),
                           archive.name, "application/zip")
    else:
        st.warning("本次沒有取得 PDF，請查看下方執行紀錄。")
    if results:
        st.table([{k: r[k] for k in ("年度", "公司代號", "公司名稱", "版本", "來源", "結果")} for r in results])
        combined = job / "download_log.csv"
        with combined.open("w", encoding="utf-8-sig", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=list(results[0]))
            writer.writeheader()
            writer.writerows(results)
        st.download_button("下載紀錄 CSV", combined.read_bytes(), combined.name, "text/csv")
    for year in run_years:
        for script in scripts:
            path = job / f"{year}_{script}.txt"
            if path.exists():
                with st.expander(f"{year} 年 {script[:2]} 執行紀錄", expanded=not pdfs):
                    st.code(path.read_text(encoding="utf-8"))
