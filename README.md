# 財報擷取系統 Financial Report Extraction

自動下載 51 家半導體與電子供應鏈公司的財務報告。選年份、按下載，檔案會依公司分資料夾存放；重複執行只會抓新文件。

![主畫面：每家公司各季財報的有無](docs/screenshot.png)

## 安裝

需要 Python 3.11 以上。

```bash
pip install .
```

動態網頁需要瀏覽器：已安裝 Edge 或 Chrome 就會直接使用；都沒有的話執行 `playwright install chromium`。

## 使用

```bash
fre                              # 開啟圖形介面
fre run -y 2024                  # 下載全部公司
fre run HonHai 美光 -y 2024 -v   # 指定公司（中英文皆可），顯示詳細過程
fre run --watch 24               # 循環執行，每 24 小時檢查一次
fre list                         # 公司清單
fre add ACME https://acme.example/investors
```

### 圖形介面

- 每家公司一列，直接看出 Q1、Q2、Q3、全年哪些已有、哪些缺少。「全年」為第四季財報或年報擇一。
- 第一次開啟會詢問要追蹤的地區、存檔位置和 SEC 信箱；之後用星號調整「常用」清單。
- 下載結束後會整理出新檔案，以及需要處理的公司和下一步。
- 網站擋下自動下載時，可把自行下載的 PDF 拖進公司明細；季別判斷錯誤可從檔案選單更正；公司本來就不發布的季別可標為「不適用」。
- 點公司可開啟檔案、看缺漏原因並重試。篩選「有缺漏」後按下載，就只重跑這些公司。
- 介面是只在本機開放的網頁，用 Edge 或 Chrome 的獨立視窗顯示。關閉視窗後程式會自動結束；正在下載時會先完成這一輪。
- 自動檢查只在視窗開著時進行，可以最小化；要長期在背景執行請用 `fre run --watch`。

檔案預設存到 `~/FinancialReports`，設定存於 `~/.fre`。

**建議填寫 SEC 聯絡信箱**（圖形介面會提示）。美國 SEC 要求自動化程式提供信箱，沒填就會略過 EDGAR；
Broadcom、TI、ADI、NXP 等公司的官網較常拒絕程式存取，主要靠這個來源。信箱只會送給 sec.gov。

## 資料來源

每家公司依序嘗試多個來源，找到並完整下載財報就停止，否則換下一個：

| 來源 | 適用 | 說明 |
|---|---|---|
| `twse` | 台灣 19 家 | 證交所電子書的正式財報 PDF。限制查詢頻率，程式會自動放慢 |
| `q4` | 美股 9 家 | Q4 Inc. 投資人關係平台的 JSON feed |
| `edgar` | 美股等 24 家 | SEC 正式申報文件（10-K、10-Q、20-F，HTML 格式） |
| `web` | 全部 | 公司官網：靜態 HTML → 年份子頁 → 瀏覽器 → 沿投資人關係連結尋找 |

網址變更或要加內建公司時，只需修改 `fre/companies.toml`。

「年份」以文件標示的為準；美股公司的 `q4` 與官網通常是會計年度，`edgar` 則是報告期末日所在年份。

## 架構

```
fre/
  companies.toml   公司與來源清單
  sources/         各來源：只負責找出文件
  matching.py      年份判斷、是否為財報
  html.py          從網頁取出連結與上下文
  browser.py       動態網頁渲染、切換年份選單
  http.py          重試、節流、安全下載
  pipeline.py      單一公司流程：找 → 篩 → 下載 → 記錄
  runner.py        多公司並行、循環執行
  control.py       暫停／停止
  library.py       已下載檔案的紀錄、季別覆蓋
  cli.py           命令列介面
  app/             圖形介面
    service.py     狀態與動作，只透過事件得知進度
    server.py      本機 HTTP 服務（隨機權杖、只綁定 127.0.0.1）
    desktop.py     開視窗、開資料夾
    static/        網頁
legacy/            1.x 原始程式，僅供對照
```

## 開發

```bash
pip install -e ".[dev]"
pytest
ruff check fre tests
```

測試使用本機伺服器，不連外部網站。`tests/test_ui.py` 會用瀏覽器操作介面，沒有瀏覽器時自動略過。
