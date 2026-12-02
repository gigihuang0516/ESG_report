# 上市公司中文永續報告書爬蟲

## 放到 GitHub
先解壓縮，將所有檔案放進同一個 GitHub 儲存庫的根目錄，讓首頁直接看得到 app.py。若要保留舊版，可建立新儲存庫。不要只上傳 ZIP。

在 Streamlit Community Cloud 建立 App，選取這個儲存庫及分支，Main file path 填 app.py，建議使用 Python 3.12。完成部署後，把產生的網頁連結給老師。

## 在自己電腦執行
在解壓縮後的資料夾開啟終端機，依序執行：

    python -m pip install -r requirements.txt
    python -m streamlit run app.py

## 網頁操作
選擇報告年度（2015 至 2025），選產業與公司，每次最多 5 家，按「開始爬蟲」。程式從內建的上市公司名錄產生這次的公司清單.xlsx，自動跑 02 與 03。單份提供 PDF，多份提供 ZIP。每次執行的檔案獨立，請在頁面仍開啟時下載。進度顯示目前處理的公司與階段。

## 資料來源與限制
上市公司名錄取自證交所「上市公司基本資料」(t187ap03_L)，出表日期 2026-12-01。選單使用當期公司簡稱及產業。個別公司的歷史年度可能尚未上市或尚未發布報告。
https://openapi.twse.com.tw/v1/opendata/t187ap03_L

02 逐家公司查詢 ESG 平台。新版無可用中文檔或連線失敗時查詢歷史 API。03 先取修正版，再取初次版。歷史下載站若發生 SSL 錯誤，會使用系統 curl 以 TLS 1.2 重試同一網址並驗證憑證。遠端站台仍可能拒絕雲端主機的連線。
https://esggenplus.twse.com.tw/inquiry/report?lang=zh-TW

sources.py 內的補充連結取自台積電及台泥官網。檔案與查詢結果均按公司與年度配對。公司官網版本在下載紀錄中另列來源，未比對它與同年度初次版或修正版是否完全相同。其他公司使用證交所的新、舊來源。
https://www.tsmc.com/chinese/aboutTSMC/dc_csr_report
https://www.tccgroupholdings.com/esg/report

若未取得 PDF，直接在網頁展開「02 執行紀錄」或「03 執行紀錄」查看原始訊息。查無資料、網站連線錯誤、檔案內容不完整會顯示在相應紀錄，僅完整寫入並通過基本 PDF 格式檢查的檔案會提供下載。

2017 年台積電與旺宏已有中文官網來源。無修正版時優先下載官網版，失敗再試申報站。下載時會顯示來源與累計 MB。歷史站 curl 以持續低速判定逾時，允許有進展的下載超過 10 分鐘。
