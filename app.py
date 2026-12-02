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


def run_step(script, job, year, bar, start, end):
    label = script.split("_", 1)[1][:-3]
    bar.progress(start, text=label)
    env = dict(os.environ, ESG_JOB_DIR=str(job), ESG_YEAR=str(year), PYTHONIOENCODING="utf-8")
    with (job / (script + ".txt")).open("w", encoding="utf-8") as log:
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
                    company = line.strip()
                    bar.progress(percent, text=company)
                elif line.startswith("狀態："):
                    bar.progress(percent, text=company + "｜" + line.strip()[3:])
            code = proc.wait()
    if code == 0:
        bar.progress(end, text=label + "完成")
    return code


st.title("永續報告書爬蟲")
year = st.selectbox("報告年度", range(2025, 2014, -1))
rows = catalog()
industry = st.selectbox("產業", ["全部產業", *sorted({r[2] for r in rows})])
options = {r[0]: r for r in rows if industry == "全部產業" or industry == r[2]}
codes = st.multiselect("上市公司（最多 5 家）", list(options), max_selections=5,
                       format_func=lambda c: f"{c} {options[c][1]}", key=industry)
scripts = ("02_篩選報告書.py", "03_下載PDF.py")
if st.button("開始爬蟲", disabled=not codes):
    workspace = tempfile.TemporaryDirectory(prefix="esg_")
    st.session_state.job = (workspace, year)
    job = Path(workspace.name)
    book = Workbook()
    sheet = book.active
    sheet.title = "公司清單"
    sheet.append(["證券代碼", "公司名稱", "產業"])
    for c in codes:
        sheet.append(options[c])
    book.save(job / "公司清單.xlsx")
    book.close()
    bar = st.progress(0)
    if run_step(scripts[0], job, year, bar, 0, 45) == 0:
        run_step(scripts[1], job, year, bar, 45, 100)

if "job" in st.session_state:
    workspace, run_year = st.session_state.job
    job = Path(workspace.name)
    folder = job / "PDF" / str(run_year)
    pdfs = sorted(folder.glob("*.pdf"))
    st.subheader(f"{run_year} 年下載結果")
    if pdfs:
        st.success(f"已取得 {len(pdfs)} 份 PDF")
        if len(pdfs) == 1:
            st.download_button("下載 " + pdfs[0].name, pdfs[0].read_bytes(), pdfs[0].name, "application/pdf")
        else:
            archive = job / f"{run_year}_永續報告書.zip"
            if not archive.exists():
                with ZipFile(archive, "w") as z:
                    for pdf in pdfs:
                        z.write(pdf, pdf.name)
            st.download_button("下載全部 PDF（ZIP）", archive.read_bytes(), archive.name, "application/zip")
    else:
        st.warning("本次沒有取得 PDF，請查看下方執行紀錄。")
    log = folder / "download_log.csv"
    if log.exists():
        with log.open(encoding="utf-8-sig") as f:
            results = list(csv.DictReader(f))
        if results:
            st.table([{k: r[k] for k in ("公司代號","公司名稱","版本","來源","結果")} for r in results])
        st.download_button("下載紀錄 CSV", log.read_bytes(), log.name, "text/csv")
    for script in scripts:
        path = job / (script + ".txt")
        if path.exists():
            with st.expander(script[:2] + " 執行紀錄", expanded=not pdfs):
                st.code(path.read_text(encoding="utf-8"))
