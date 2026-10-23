# Excel Duplicate Tool — 專案維護文件

> 文件版本：1.2  
> 建立日期：2026-10-23  
> 程式版本：V1.0（已完成測試的穩定版）  
> 文件用途：跨對話延續開發、修改程式、驗收與重新打包 Windows EXE。  
> **注意：本文件依已確認的開發紀錄整理，尚未逐行核對完整 `excel_duplicate_tool.py`。程式碼本身是實作的最終依據。**

## 1. 專案目標

開發可在 Windows 上執行的 Excel 重複資料比對與清理工具。使用者選擇同一個 `.xlsx` 活頁簿內的兩個工作表，指定共同欄位（預設優先建議 `order_no`），決定保留哪一個工作表的資料，先預覽重複資料，再執行清理；保留原始檔，另存清理結果與刪除紀錄。

## 2. 執行環境與技術

- 專案路徑：`C:\Excel-Duplicate-Tool`
- 主要程式：`excel_duplicate_tool.py`
- 備份程式：`excel_duplicate_tool_backup_v1.py`（使用者已複製；檔名以實際磁碟為準）
- 作業系統：Windows
- 開發環境：Python 3.14（先前套件安裝位置：`C:\Python314\Lib\site-packages`）
- 主要套件：`openpyxl`、`customtkinter` 6.0.0、`Pillow` 12.3.0、`PyInstaller` 6.22.3
- 其他使用的標準函式庫：`tkinter`、`hashlib`、`pathlib`、`datetime`
- 主介面採 Tkinter/ttk，三個操作按鈕使用 CustomTkinter。
- 目前未使用專案內 `.venv`；是否改用虛擬環境留待後續評估。

## 3. V1.0 已確認功能

### 3.1 檔案與工作表選擇

- 選擇 `.xlsx` Excel 檔案。
- 讀取活頁簿工作表清單，自動帶入 Sheet A / Sheet B 選單。
- 不允許選取相同工作表；不足兩個工作表時應提示。
- 根據兩張工作表共同的欄位名稱建立比對欄位選單，優先建議 `order_no`。
- 可以指定優先保留 Sheet A 或 Sheet B；目前預設優先保留 B。

### 3.2 比對與預覽

- 按「開始比對」後，計算非優先保留工作表中與保留工作表相同的鍵值資料。
- 顯示重複資料列數、重複鍵值數等比對結果。
- 按「查看明細」可在獨立視窗查看重複鍵值清單。
- 未完成有效比對、或沒有重複資料時，相關操作按鈕保持停用。
- 更換檔案、工作表、比對欄位或優先保留選項時，原比對結果失效，需重新比對。
- 比對時記錄原始檔案 SHA-256；清理前重新檢查檔案是否被修改，若有變更則要求重新比對。

### 3.3 清理與輸出

- 執行清理前先顯示確認對話框。
- 依選定的優先保留工作表刪除另一張工作表中的重複資料列。
- 刪除前先建立「刪除紀錄」工作表，記錄刪除時間、來源工作表、原始列號及原始列資料。
- 刪除列由後往前處理，避免列號位移。
- 原始 Excel 檔案不覆寫；輸出新檔，檔名格式：`原檔名_清理完成_YYYYMMDD_HHMMSS.xlsx`。
- 清理完成後重設比對狀態。

### 3.4 介面

- 主視窗原先設定約 `700x620`；實際尺寸以最新原始碼為準。
- 三個按鈕水平排列、大小一致、淺灰色圓角卡片，圖示在上、文字在下：
  - 開始比對：放大鏡
  - 查看明細：清單
  - 執行清理：圓圈勾選
- 按鈕使用 `ctk.CTkButton`，圖示以 Pillow 繪製並轉為 `ctk.CTkImage`。
- 已使用的按鈕設定：`width=140`、`height=85`、`corner_radius=15`、`fg_color="#E8EDF2"`、`hover_color="#D5DEE8"`、`text_color="#25364A"`。
- **CustomTkinter 的狀態更新使用 `.configure(...)`，不要使用 `.config(...)`**；例如 `clean_button.configure(state="disabled")`。

## 4. 已知程式結構（以最新 `.py` 核對）

| 函式／變數 | 已知用途 |
|---|---|
| `select_file()` | 選擇檔案並更新相關選項 |
| `compare_data()` | 讀取並比對工作表，產生預覽資料 |
| `reset_compare_result()` | 清除比對狀態、停用按鈕 |
| `show_duplicate_details()` | 顯示重複鍵值明細 |
| `clean_excel()` | 清理確認、呼叫清理流程、顯示結果 |
| `perform_excel_cleanup()` | 建立刪除紀錄、刪除重複列、另存新檔 |
| `get_file_hash()` | 計算 SHA-256 檔案雜湊 |
| `compare_result` | 暫存比對結果及清理驗證所需資料 |
| `compare_button` / `detail_button` / `clean_button` | 三個 CustomTkinter 操作按鈕 |

已知 `compare_result` 包含：`file_path`、`sheet_a`、`sheet_b`、`column`、`keep_sheet`、`duplicate_rows`、`file_hash`、`duplicate_values`。具體資料型別與其他欄位待原始碼確認。

## 5. EXE 打包與發布

### 5.1 打包前

1. 先備份目前可正常執行的 `.py` 與既有 EXE。
2. 在一般使用者權限的 PowerShell / VS Code Terminal 執行，避免以系統管理員身分執行 PyInstaller。
3. 確認 `python excel_duplicate_tool.py` 可正常執行。

### 5.2 已測試成功的打包指令

```powershell
cd C:\Excel-Duplicate-Tool
python -m PyInstaller --onefile --windowed --collect-all customtkinter --name Excel-Duplicate-Tool excel_duplicate_tool.py
```

- `--onefile`：單一 EXE。
- `--windowed`：不顯示命令列視窗。
- `--collect-all customtkinter`：收集 CustomTkinter 需要的資源。
- 預期輸出：`C:\Excel-Duplicate-Tool\dist\Excel-Duplicate-Tool.exe`。
- 打包會建立 `build` 資料夾及 `.spec` 檔案；交付同事通常只需 EXE。
- **重新打包前應先確認使用的是最新已測試的 `.py`；不要誤用備份檔。**

### 5.3 已完成的測試

- EXE 正常啟動，三個圖示與圓角按鈕正常顯示。
- Excel 選檔、工作表與欄位選擇、重複比對、查看明細正常。
- 清理成功產生新檔，原始檔未被覆寫，刪除紀錄正常。
- 將 EXE 單獨複製到桌面其他資料夾，仍可啟動並選取 Excel 檔案。
- **尚未確認：在完全沒有安裝 Python 的另一台 Windows 電腦上測試。**

## 6. 後續修改作業規則

1. **先取得最新版 `excel_duplicate_tool.py`**：不要只根據 MD 猜測實際程式碼。
2. 先閱讀本文件，確認已完成的規格及使用者要改的範圍。
3. 修改前先備份原始碼與上一版 EXE。
4. 每次只修改一小段，明確指出「搜尋位置／替換起點與終點／新增內容」。
5. 每步完成後執行程式並測試，使用者確認正常才進下一步。
6. 優先保留既有清理規則、原始檔保護、刪除紀錄及檔案變更檢查。
7. 介面調整保持「圖示在上、文字在下」及三按鈕一致；除非使用者明確要求，不重新討論或變更排列方式。
8. 功能測試完成後更新本 MD 的功能說明、程式結構、測試結果與版本紀錄。
9. 再次使用 PyInstaller 打包，測試新 EXE，保留上一個穩定版以供回復。
10. **版本同步規則**：每次程式改版完成並通過測試後，必須同步更新 `Excel_Duplicate_Tool_PROJECT.md`，記錄程式版本號與更新日期、本次新增／修改／修正內容、受影響的 Python 函式、功能測試結果、Windows EXE 打包與測試狀態，以及尚未完成的功能或已知問題。每次改版應同時交付最新版 `excel_duplicate_tool.py` 與 `Excel_Duplicate_Tool_PROJECT.md`，並保留上一個已驗證的穩定版本以便還原。本規則適用於 V1.1 及後續版本，除非使用者明確要求變更。

## 7. 版本紀錄

| 版本 | 日期 | 內容 | 狀態 |
|---|---|---|---|
| V1.0 | 2026-10 | Excel 跨工作表重複比對、預覽、刪除紀錄、原檔保護、CustomTkinter 圓角介面、EXE 打包 | 已測試穩定 |
| V1.1 | 待定 | 待使用者指定改良項目 | 未開始 |

## 8. 未來可選改良（尚未承諾實作）

- 長時間比對／清理時顯示進度。
- 清理前後筆數摘要。
- 版本資訊與關於視窗。
- 更完整的例外處理與部署驗證。

## 9. 下次繼續開發時提供的資料

**必要：** 先從 GitHub `main` 分支讀取最新 `excel_duplicate_tool.py`，並確認與 MD 版本紀錄一致。  
**建議：** 本 `Excel_Duplicate_Tool_PROJECT.md`、新功能需求描述，以及必要的去識別化測試 Excel。  
**不必每次提供：** 舊 EXE，除非要調查僅在 EXE 發生的問題。

> 維護原則：MD 是規格與進度記錄；`.py` 是實際可修改的程式來源。兩者搭配，才能可靠地延續開發。

## 10. GitHub 儲存庫與同步流程

- GitHub 帳號：`kitsa0129-crypto`。
- 私人儲存庫：`kitsa0129-crypto/Excel-Duplicate-Tool`。
- 儲存庫網址：<https://github.com/kitsa0129-crypto/Excel-Duplicate-Tool>。
- 預設分支：`main`。
- 主要程式路徑：`excel_duplicate_tool.py`。
- 維護文件路徑：`Excel_Duplicate_Tool_PROJECT.md`。
- **主要版本來源**：以 GitHub `main` 分支上已確認的檔案為準；ChatGPT 專案附件與個人電腦副本可能不是最新版。
- **每次開始開發**：先讀取 GitHub 上最新 `.md` 與 `.py`，確認程式版本、既有規則及上次進度，再決定修改範圍。
- **每次改版完成**：先進行功能測試；通過後同步更新 Python 原始碼與本 MD，寫明版本、變更項目、受影響函式、測試結果、EXE 打包狀態與待辦事項，並提交 GitHub。若尚未測試或尚未打包，必須明確標示，不得寫成已完成。
- **版本還原**：利用 GitHub Commit 歷史查找舊版；重大修改前建議保留穩定版本的標籤或備份。不要直接覆寫未知版本或刪除歷史紀錄。
- **安全原則**：儲存庫維持 Private；不得提交密碼、API 金鑰、連線憑證、真實客戶資料、含敏感資訊的測試 Excel，或不必要的打包產物。
- **權限與限制**：GitHub 連線授權可用時，ChatGPT 可依實際工具權限讀取及提交檔案；但 GitHub 更新不會自動同步覆蓋 ChatGPT 專案首頁附件，也不代表使用者本機檔案或 EXE 已同步更新。
- **建議提交方式**：功能程式修改與對應文件更新盡量一起提交，提交訊息清楚描述改版目的；文件單獨修訂則可獨立提交。
