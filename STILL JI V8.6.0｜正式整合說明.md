# STILL JI V8.6｜正式整合候選包

本套件將原 V8.5.2 正式主程式與台企銀 TXT 核帳模組整合為同一個 Apps Script 專案，統一正式環境連線與選單。

## 檔案
- `STILL JI V8.6.0｜正式整合候選.gs`：完整主程式及核帳模組
- `BankReconcileUpload.html`：台企銀 TXT 預覽、匯入及逐筆人工確認介面
- `PaidAudit.html`：PAID 資料唯讀檢查介面

## 正式環境保護
- 唯一正式試算表：`1F_iO3anYU0V9FpryvVn1LfmEFO4HSox9JFk5gsmtgzo`
- 透過主程式 `productionSpreadsheet_()` 驗證 STILLJI_ENV、正式 ID、TEST ID 與正式表名稱。
- 核帳模組共用主程式 `PAY_SHEET_NAME_`、`PAY_HEADERS_` 與 `paymentLedger_(ss,false)`；不另建付款管理表。
- 整合後只有一個 `onOpen()`，不會重複宣告選單。
- 銀行匯入只新增銀行交易、候選及稽核紀錄；不會自動把訂單改成 PAID。
- 只有管理員逐筆確認後才更新 PAID 與核對時間。

## 安裝前必讀
**這是 GitHub 上的整合候選包，不代表已部署到 Apps Script。** GitHub 更新不會自動更新 Apps Script。
不要把整份 .gs 貼進仍保留舊版程式的專案，否則可能出現重複宣告。部署時必須先備份，再以整套檔案取代舊版程式檔，並確認同一專案內沒有重複的全域常數或函式。

## 尚未完成的正式驗證
台企銀 TXT 解析器尚未在正式 Apps Script 執行環境完成驗證。正式匯入前，必須以已遮蔽帳號及個資的實際 TXT 樣本核對收入欄、支出欄、餘額欄與日期時間。若解析結果有任何未辨識行，先不要匯入。請勿將含完整帳號的銀行明細上傳到公開 GitHub。

## 特別提醒
主程式內的 `productionPreflightReadOnly()` 是初始資料環境檢查，遇到既有資料列會安全停止；不要在已有正式訂單資料的情況下執行它。選單中的「正式環境連線檢查（唯讀）」只檢查正式連線與待付款筆數，不會清空或改寫資料。
