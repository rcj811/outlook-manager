# Outlook 郵件管家

以「傳統版 Outlook」作為資料庫的 Windows 前端程式，用來**自動整理郵件**、管理聯絡人分類、查看往來紀錄，以及備份壓縮 PST。

## 主要功能

| 畫面 | 功能 |
|---|---|
| 郵件 | 左側「整理資料夾」（收件匣（未整理）→ 重要 → 追蹤 → 已結案）與 Outlook 資料夾；清單依資料夾顏色上色；**在信上按右鍵**即可「設定追蹤」「已結案」「移到重要」、把寄件者加入重要聯絡人、移回收件匣；預覽窗格可回覆、轉寄、看附件 |
| 聯絡人 | 依 Outlook 類別分組、設定類別、勾選多人寄信、加入自動整理名單、匯出 CSV |
| 往來紀錄 | 選一位聯絡人或整家公司（同網域），以時間軸顯示：左邊是對方寄來、右邊是我寄出，同主旨自動串成一串；可匯出 CSV、列印或存成 PDF |
| 備份 | 自動找出 PST，壓縮成 ZIP／7z（可加密碼，需 7-Zip），只保留最近 N 份；可只匯出某段日期的信；可設定 Windows 工作排程自動備份 |
| 整理規則 | 設定整理資料夾（自動／手動）、顏色、右鍵文字、重要聯絡人名單（Email 或 @網域）、何時整理、移動或複製 |
| 設定 | 字型大小（5 級）、郵件內文縮放、字型、郵件範本、簽名 |

右上角 **A− / A＋**（或 Ctrl＋加號／減號）可隨時調整整個畫面的字型大小。

## 系統需求

- Windows 10 / 11
- **傳統版 Outlook**（Microsoft 365、Outlook 2016／2019／2021／2024 桌面版）。
  新版 Outlook 沒有開放程式介面，但兩版可以同時安裝；程式會自動偵測。
- 不需要另外安裝 .NET（執行檔已內含）。
- 若要用 7z 格式或替壓縮檔加密碼，需要安裝 [7-Zip](https://www.7-zip.org)。

## 下載

到 GitHub 的 **Actions → build → 最新一次成功的執行 → Artifacts → `OutlookManager-win-x64`** 下載，解壓縮後執行 `OutlookManager.exe`。

## 使用方式

1. 第一次開啟前，請確認 Outlook 本身可以正常收信。
2. 到「整理規則」，在「重要」加入重要聯絡人（可從聯絡人挑選，或輸入 `@公司網域` 代表整家公司）。
3. 之後每次開啟程式，這些人的信會自動移到 Outlook「收件匣」底下的「重要」資料夾；程式開著時每分鐘也會整理新信。
4. 在信上按右鍵 →「設定追蹤」移到「追蹤」，處理完再按右鍵 →「已結案」。移到追蹤／已結案的信不會再被自動搬走。

所有資料夾都是真的 Outlook 資料夾，打開 Outlook 也看得到。

## 備份與還原

- **完整備份**：PST 在 Outlook 開著時會被鎖住，按「立即備份」時程式會詢問是否先關閉 Outlook，備份完成後自動重新開啟。
- **日期範圍**：不用關 Outlook，程式會把該期間的收件匣（含子資料夾）與寄件備份複製到新的 PST 再壓縮。
- **排程**：使用 Windows 工作排程器，程式沒開也會照時間備份；結果記錄在「備份紀錄」。
- **還原**：把壓縮檔解開，在 Outlook「檔案 → 開啟和匯出 → 開啟 Outlook 資料檔」選擇 PST。

## 注意事項

- 寄信時若 Outlook 跳出「有程式嘗試傳送電子郵件」的安全提示，代表防毒軟體狀態未被 Outlook 認可，按「允許」即可。
- 若信箱是 POP3、平常又用新版 Outlook 收信，信件會存在微軟雲端，傳統版看不到，本程式也讀不到。
- 沒有安裝傳統版 Outlook 時，可以選「示範模式」先看畫面（資料不會儲存）。
- 設定檔：`%AppData%\OutlookManager\settings.json`

## 開發

```
dotnet run --project tests/OutlookManager.Core.Tests     # 核心邏輯測試（可在任何平台執行）
dotnet run --project src/OutlookManager.App -- --demo    # 示範模式（Windows）
```

- `src/OutlookManager.Core`：整理規則、往來紀錄、備份、設定（不依賴 Windows，可單元測試）
- `src/OutlookManager.App`：WinForms 介面與 Outlook COM 存取（late binding，不需安裝 Office PIA）
- `OutlookManager.exe --selftest log.txt`：用示範資料開啟所有畫面的自我測試（GitHub Actions 會執行）
