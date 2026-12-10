# 對照公司官網發布的中文完整版。證交所正常回傳時仍優先使用申報版。
OFFICIAL = {
    ("2337", 2017): "https://www.mxic.com.tw/zh-tw/about/ESG/Documents/2017_Macronix_CSR_Report_Chinese.pdf",
    ("2330", 2015): "https://esg.tsmc.com/file/public/c_all_104.pdf",
    ("2330", 2016): "https://esg.tsmc.com/file/public/c_all(7).pdf",
    ("2330", 2017): "https://esg.tsmc.com/download/csr/2018_tsmc_csr/chinese/pdf/c_all.pdf",
    ("2330", 2018): "https://esg.tsmc.com/file/public/c_all(1).pdf",
    ("2330", 2024): "https://esg.tsmc.com/zh-Hant/file/public/2024-TSMC-Sustainability-Report-c.pdf",
    ("2330", 2025): "https://esg.tsmc.com/file/public/2025-TSMC-Sustainability-Report-c.pdf",
    ("2330", 2023): "https://esg.tsmc.com/zh-Hant/file/public/c-all_112.pdf",
    ("2330", 2022): "https://esg.tsmc.com/zh-Hant/file/public/c-all_111.pdf",
    ("2330", 2019): "https://esg.tsmc.com/file/public/c-all_108.pdf",
    ("1101", 2015): "https://media.taiwancement.com/web_tcc/comm/pdf/Sustainability_Report/2015/report_2015.pdf",
    ("1101", 2016): "https://media.taiwancement.com/web_tcc/comm/pdf/Sustainability_Report/2016/report_2016.pdf",
    ("1101", 2017): "https://media.taiwancement.com/web_tcc/comm/pdf/Sustainability_Report/2017/report_2017.pdf",
    ("1101", 2018): "https://media.taiwancement.com/web_tcc/comm/pdf/Sustainability_Report/2018/report_2018.pdf",
    ("1101", 2020): "https://media.taiwancement.com/web_tcc/comm/pdf/Sustainability_Report/2020/report_2020_all.pdf",
    ("1101", 2021): "https://media.taiwancement.com/web_tcc/comm/pdf/Sustainability_Report/2021/report_2021_all.pdf",
    ("1101", 2022): "https://media.taiwancement.com/web_tcc/comm/pdf/Sustainability_Report/2022/report_2022_all.pdf",
    ("1101", 2023): "https://media.taiwancement.com/web_tcc/comm/pdf/Sustainability_Report/2023/tw/report_2023_all_大.pdf",
    ("1101", 2024): "https://media.taiwancement.com/web_tcc/comm/pdf/Sustainability_Report/2024/TW/台泥2024年永續報告書.pdf",
    ("1101", 2025): "https://media.taiwancement.com/web_tcc/comm/pdf/Sustainability_Report/2025/TW/台泥2025年度永續報告書_TCC 2025 Sustainability Report.pdf",
    ("2330", 2020): "https://esg.tsmc.com/download/csr/2020-csr-report/chinese/pdf/c-all.pdf",
    ("2330", 2021): "https://esg.tsmc.com/download/file/2021_sustainabilityReport/chinese/c-all.pdf",
    ("1101", 2019): "https://media.taiwancement.com/web_tcc/comm/pdf/Sustainability_Report/2019/report_2019_all.pdf",
}


def official_pdf(code, year):
    return OFFICIAL.get((str(code), int(year)), "")
