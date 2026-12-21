# 阿劉劉的台股持股儀表板

以瀏覽器呈現每月台股持股、損益、排名與個股走勢。可直接匯入 `.xlsx`，也可透過 Python 指令先轉成 `stock_yyyymm.json`。

## 功能

- 月份與交易日切換
- 全部持股與個股兩種儀表板檢視
- 總成本、市值、收益、報酬率與法人買賣超
- 個股歷史走勢、期間統計、持股調整與排行
- 依代號、名稱、成本、市值、收益及報酬率排序及搜尋
- 開啟玩股網、鉅亨網或 Yahoo 股市個股頁面
- 匯入及下載 `stock_yyyymm.json`

## 檔案說明

| 檔案 | 說明 |
| --- | --- |
| `index.html` | 儀表板介面、Excel 解析及資料視覺化 |
| `convert_excel.py` | 以 Python 將月份 Excel 轉為 JSON |
| `stock_202612.json` | 範例月份資料 |
| `config.json` | 版本資訊、個股連結及網站設定 |

## 快速開始

### 方法一：瀏覽器直接使用

直接開啟 `index.html`。頁面會嘗試載入目錄中的 `stock_yyyymm.json`；若找不到資料，可使用介面中的「匯入 Excel (.xlsx)」或「匯入 JSON」。

直接開啟本機檔案時，瀏覽器可能限制目錄自動掃描與部分讀取功能。建議使用本機 HTTP 伺服器：

```powershell
cd D:\Jax\Src\GoogleAI\Stock
python -m http.server 8000
```

然後開啟：

```text
http://localhost:8000/
```

也可指定月份或檔案：

```text
http://localhost:8000/?month=202612
http://localhost:8000/?file=stock_202612.json
```

### 方法二：使用 Python 轉檔

轉換指定的 Excel：

```powershell
python convert_excel.py 阿股股_202612.xlsx
```

轉換目前目錄下全部 `.xlsx`：

```powershell
python convert_excel.py
```

轉檔成功後會產生，例如：

```text
stock_202612.json
```

再啟動本機伺服器即可載入。

## Excel 格式

Excel 每個工作表名稱需使用日期格式，例如：

```text
2026-12-01
2026/12/01
20261201
```

持股資料表的標題欄位建議包含：

- `名稱`
- `股號`（或 `代號`）
- `備註`
- `成本股數`
- `每股成本`
- `總成本價`
- `收盤`
- `收益`
- `收益百分比`
- `外資(張)`
- `投信(張)`
- `漲跌`

摘要列可包含：

- `總支出`
- `總收益`
- `投報率`

## JSON 資料結構

產生的 JSON 包含：

- `metadata`：來源檔案、月份、交易日與股票總數
- `portfolio_summary`：最新與期初摘要、期間變化、最佳／最差交易日及排名
- `daily_snapshots`：每個交易日的持股快照
- `stocks`：依股票代號彙整的歷史資料與期間統計

匯入畫面後可使用「下載 JSON」保存轉換結果。

## Git 與 GitHub 同步

此專案的 GitHub 遠端儲存庫為 `https://github.com/p8bw2jnvww-create/stock.git`，主要分支為 `main`。

### 在 VS Code 開啟專案

若尚未將專案下載到電腦，可在 VS Code 開啟命令選擇區（`Ctrl+Shift+P`），選擇 **Git: Clone**，貼上儲存庫網址，選擇本機資料夾，完成後開啟該專案。

也可以在終端機執行：

```powershell
git clone https://github.com/p8bw2jnvww-create/stock.git
cd stock
code .
```

### 將本機修改同步到 GitHub

在 VS Code 開啟專案並完成修改後：

1. 開啟左側 **原始檔控制**（Source Control）面板，或按 `Ctrl+Shift+G`。
2. 檢視變更清單，確認要提交的檔案；點選檔案旁的 `+` 將其加入暫存區。若要加入所有變更，使用變更區旁的 `+`。
3. 在訊息欄輸入提交說明，例如 `docs: add GitHub workflow to README`，按 **Commit**。
4. 按 **Sync Changes** 同步。首次同步或遠端有新提交時，VS Code 可能會先要求 Pull；確認合併結果後再同步。

等效的終端機指令如下（以下以 `README.md` 為例）：

```powershell
git status
git add README.md
git commit -m "docs: add GitHub workflow to README"
git pull --rebase origin main
git push origin main
```

若要提交所有修改，可將 `git add README.md` 改為 `git add .`。執行前請先用 `git status` 檢查變更，避免提交不應上傳的檔案。

常用指令：

| 指令 | 用途 |
| --- | --- |
| `git status` | 查看目前分支與修改狀態 |
| `git add <檔案>` | 選擇要納入提交的修改 |
| `git commit -m "訊息"` | 建立本機提交 |
| `git pull --rebase origin main` | 取得遠端更新，並將本機提交接在遠端更新之後 |
| `git push origin main` | 將本機提交推送到 GitHub |

若 `git pull --rebase` 遇到衝突，先在 VS Code 開啟標示衝突的檔案，選擇並整理正確內容，儲存後執行 `git add <檔案>` 和 `git rebase --continue`。完成 rebase 後再執行 `git push origin main`。請勿在尚未確認衝突內容時直接覆蓋檔案。

## 注意事項

- 收盤漲跌、收益及法人買賣超欄位若來源為空或 `-`，會轉為相應的空值或零值。
- 報酬率區分兩種格式：`return_rate` 為小數比率，`return_pct` 為百分比數值。
- 外資、投信買賣超以「張」表示。
- 台灣市場的漲、跌顏色依畫面定義為：紅色表示漲、正收益及買超；綠色表示跌、虧損及賣超。
