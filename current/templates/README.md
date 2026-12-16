# Excel 範本下載與更新紀錄

更新日期：2026-12-14

## 最新版：SRAM Extra BLK Failure Analysis v13.9

**[下載 v13.9 Excel 範本（.xlsm）](https://raw.githubusercontent.com/LienHC/asc-wafer-fail-address/main/current/templates/SRAM%20Extra%20BLK%20Failure%20%20Analysis_v13.9.xlsm)**

[檢視檔案](SRAM%20Extra%20BLK%20Failure%20%20Analysis_v13.9.xlsm) · [完整更新紀錄](../RELEASE_NOTES.md) · [操作說明](../README.md) · [W/R 報表說明](../docs/WR_PERFORMANCE.md)

完整 VBA 已內嵌。下載後以 Windows 桌面版 Excel 開啟，依公司規範允許此活頁簿的巨集，再使用「匯入並分析」或「Refresh Maps」。日常執行不需 Python，也不需手動匯入 VBA。

檔名為 `SRAM Extra BLK Failure  Analysis_v13.9.xlsm`；`Failure` 與 `Analysis` 之間保留兩個空白。此下載連結指向 `main` 上已合併修復的檔案。

## v13.9 Scan／March 整合表

Scan、March 等 Pattern 共用一張總表，各占一列。每個 WT 欄組列出自身的 DC Pass Chips 與四類失效率。

## v13.8 Fail Type Summary

將 W&R Performance 改名為 Fail Type Summary，移除獨立 Scan W-R Performance 分頁。Scan 和其他 Pattern 都可在總表查看。

## v13.7 W/R 分母修正

WT1、WT2、WT3 使用各自的 DC Pass Count。總表、詳細表、圖表和 Scan 報表沿用同一套 WT 計數。

## v13.6 凍結窗格修正

修正 FreezePanes 1004。若 Excel 無法凍結窗格，已產生的 FBC 比對表仍可用，並繼續更新 Wafer Maps 與 W/R Performance。已用 WT1～WT3 模擬 ASC 驗證正常匯入與模擬 1004 兩種情況。

## v13.4 更新內容（2026-11-20）

- 修復開啟 Excel 時「載入 WRPerformance 時發生錯誤」。
- 以原生 Excel 重建 VBA 專案，只替換 VBA 封裝；保留全部 19 個模組的程式邏輯、原有工作表、按鈕及設定。
- 保留 W/R、Scan W-R 報表與 Source Row 來源列跳轉功能。
- 修正 W/R 測試入口與過期列號，新增報表儲存重開檢查。
- 修復已透過 [PR #2](https://github.com/LienHC/asc-wafer-fail-address/pull/2) 合併至 `main`。

## 驗證結果

本機 Excel 16.0 原生測試已通過：

- W/R 與 Scan W-R 報表：3 WT／2 Pattern、15 種精確組合、灰底 Chip 排除與計數。
- 重跑、零分母與報表失效清理。
- Fail Analysis／Chip Fail Details 的 Source Row 選取跳轉，包含無效選取與事件狀態恢復。
- 儲存後重新開啟，報表數值與圖表保持完整。
- 靜態核對全部 19 個模組及非 VBA 活頁簿內容。

驗證採合成資料，尚未以公司正式 ASC 執行完整匯入；Excel 2016 實機相容性亦未另行驗證。

## Address Data Auto output - TNO by WT v1.5

[下載 v1.5（.xlsm）](Address%20Data%20Auto%20output%20-%20TNO%20by%20WT_v1.5.xlsm?raw=true)

1. 在 Windows 桌面版 Excel 開啟範本並啟用巨集。在 Config A 欄從第 2 列輸入大於等於 100 的整數 TNO，B 欄 Item Name 選填。輸入超過 15 位的 TNO 前，先將對應的 A 欄儲存格設為文字。
2. 執行 **Import ASC and Export Wafers** 選取 ASC。每個輸出 WT 分頁依 Config 順序顯示 TNO。超過 15 位的表頭以文字儲存，保留所有數字。
3. Config 讀到 A 欄最後一筆。Excel 每張工作表有 16,384 欄，扣除 7 欄地址及 Cat 欄位後，每張 WT 分頁可容納 16,377 個 TNO。

## Address Data Auto output - TNO by WT v1.4

[下載 v1.4（.xlsm）](Address%20Data%20Auto%20output%20-%20TNO%20by%20WT_v1.4.xlsm?raw=true)

1. 在 Windows 桌面版 Excel 開啟範本並啟用巨集。Config A 欄填有效 TNO。B 欄 Item Name 選填，有填才會成為 TNO 表頭的註解。
2. 使用 **Import ASC and Export Wafers** 選取 ASC。左下角狀態列顯示整體進度、目前 wafer／WT 和處理階段。Config 的 **Export Log** 從 D7:F7 開始，記錄來源、狀態與輸出路徑或訊息。
3. 每片 wafer 匯出一個活頁簿，只有 #01WT1、#01WT2 這類地址分頁。表頭的數字 TNO 由下往上排列，Fail 標記 1 以淡紅色顯示，最後一欄是各 WT 的 TNO=1000 BL=1 Cat。

已用模擬 ASC 驗證只填 TNO 即可輸出正確的 Address、Fail 標記與 BL=1 Cat，以及 Export Log 對齊。

## Address Data Auto output - TNO by WT v1.0

[下載 v1.0（.xlsm）](Address%20Data%20Auto%20output%20-%20TNO%20by%20WT_v1.0.xlsm?raw=true)

1. 在 Windows 桌面版 Excel 開啟範本並啟用巨集。Config 的 A:C 為 TNO、Item Name、Test Voltage，合併原有 Monitor 與 Function 測試項目。
2. 從 Config 執行批次匯出並選取 ASC 檔案。每片 wafer 輸出一個 .xlsm，每個 WT 各有一張地址表，例如 #01WT1、#01WT2。單獨匯入 WT2 時會保留 WT2。
3. 地址表依序顯示 X／Y／BLK／WL／BL／IO、各 TNO 的 Fail 標記，以及最後一欄 BL=1 Cat。表頭是數字 TNO，測試名稱可查看 Excel 註解。Cat 取自同一 WT 的 TNO=1000。結果活頁簿包含各 WT 的地址表及 Cat Wafer Map。
4. 開啟結果檔並啟用巨集，雙擊 Cat Wafer Map 上的晶粒即可篩選該 WT 的地址表。

已用兩片模擬晶圓驗證分片、WT 命名、數字表頭與註解、BL=1 Cat 及晶粒篩選。

## Address Data Auto output v1.10

[下載 v1.10（.xlsm）](Address%20Data%20Auto%20output_v1.10.xlsm?raw=true)

1. Config A 欄 Monitor 與 D 欄 Function 可輸入大於等於 100 的整數 TNO，讀取範圍延伸到各欄最後一筆。超過 15 位的 TNO 請先將儲存格設為文字再輸入。
2. 使用批次匯出按鈕選取 ASC。Fail Address 和 Fail BLK 保留完整 TNO，雙擊 Cat Wafer Map 上的 Chip 可從 Chip Fail Details 查看各 WT 的 FBC 和失效位址。
3. Fail Address 的 TNO 欄數受 Excel 單張工作表限制。相同 Config 內的 TNO 數乘以匯出 WT 數，最多可使用 16,376 欄。

## Address Data Auto output v1.9

[下載 v1.9（.xlsm）](Address%20Data%20Auto%20output_v1.9.xlsm?raw=true)

1. 在 Windows 桌面版 Excel 開啟範本並啟用巨集，選取 ASC 檔案執行批次匯出。完成視窗顯示輸出檔數與運行時間。有警告或錯誤時，詳細資訊在 `Config!O`。
2. 開啟匯出的 `.xlsm` 並啟用巨集。在 **Cat Wafer Map** 雙擊 Chip，開啟 **Chip Fail Details**。
3. 檢查各 WT／TNO 的測試項目、Fail BLK 數及 FBC 加總，再查看 BLK／WL／BL／IO 與來源列。覆蓋狀態以同一 WT／TNO／BLK 的 FBC 與已記錄 Address 數比較，可辨識部分記錄、完全缺少 Address，以及 FBC 缺失。

`Config!K12` 可設定 Fail Address H 欄的 BL=0 模式。已以 WT1／WT2 模擬 ASC 驗證批次匯出、結果檔重新開啟及 Chip 明細。


## Address Data Auto output v1.8

[下載 v1.8（.xlsm）](Address%20Data%20Auto%20output_v1.8.xlsm?raw=true)

Fail Address 的 G 欄 `BL=1` 沿用原 Cat 數值，H 欄 `BL=0` 顯示所選模式的分類，TNO 從 I 欄開始。

- **First Fail Cat（預設）** 從第一個出現 Fail Bit 的站點取得 `Config!G` 的 Cat。
- **C20 in WT2/WT3** 若 WT1 Cat 不屬於 C1／C2，且該 Address 首次出現在 WT2／WT3，H 欄輸出 20。WT1 已出現的 Address 沿用首次 Fail Cat。

在 `Config!K12` 選擇模式後執行批次匯出。已用 WT1／WT2 模擬 ASC 確認兩種模式分別輸出 9 與 20。

## 其他範本與歷史版本

| 檔案 | 下載 | 說明 |
| --- | --- | --- |
| Address Data Auto output v1.6 | [下載 .xlsm](https://raw.githubusercontent.com/LienHC/asc-wafer-fail-address/main/current/templates/Address%20Data%20Auto%20output_v1.6.xlsm) | 獨立工具，使用自己的版本編號 |
| SRAM Analysis v13.4 | [下載歷史版](SRAM%20Extra%20BLK%20Failure%20%20Analysis_v13.4.xlsm?raw=true) | VBA 載入修復 |
| SRAM Analysis v13.3 | [下載歷史版](https://raw.githubusercontent.com/LienHC/asc-wafer-fail-address/main/current/templates/SRAM%20Extra%20BLK%20Failure%20%20Analysis_v13.3.xlsm) | 新增 Scan W-R Performance；本次 VBA 載入修復請使用 v13.4 |
| SRAM Analysis v13.2 | [下載歷史版](https://raw.githubusercontent.com/LienHC/asc-wafer-fail-address/main/current/templates/SRAM%20Extra%20BLK%20Failure%20%20Analysis_v13.2.xlsm) | 新增 W&R Performance |
| SRAM Analysis v13.1 | [下載歷史版](https://raw.githubusercontent.com/LienHC/asc-wafer-fail-address/main/current/templates/SRAM%20Extra%20BLK%20Failure%20%20Analysis_v13.1.xlsm) | 保留供歷史比對 |

[返回專案首頁](../../README.md)
