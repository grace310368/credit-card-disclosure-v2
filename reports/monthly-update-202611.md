# 月更新檢討報告：115年11月（GitHub Actions）

- 產生時間：2026-12-16T04:32:42
- 目標月：115年12月（YYYYMM 202612），block 新建，起始列 1036
- 銀行抓取：成功 9／部分 0／失敗 1，缺少 []
- 讀回驗證：ok；百分比稽核異常 0 格（掃 94 個 block）
- 回寫總耗時：23.2 秒

## 各銀行抓取

| 銀行 | 狀態 | 資料月 | 秒數 | 重試 | 錯誤 |
|---|---|---|---|---|---|
| 聯邦銀行 | failed | 115年12月 | 9.0 | 是 | <urlopen error [Errno 111] Connection refused> |
| 國泰世華銀行 | success | 115年11月 | 4.0 |  |  |
| 玉山銀行 | success | 115年11月 | 4.0 |  |  |
| 台北富邦銀行 | success | 115年11月 | 3.0 |  |  |
| 台新銀行 | success | 115年11月 | 3.0 |  |  |
| 中國信託商業銀行 | success | 115年06月 | 2.0 |  |  |
| 星展銀行 | success | 115年11月 | 1.0 |  |  |
| 永豐銀行 | success | 115年11月 | 1.0 |  |  |
| 第一銀行 | success | 115年11月 | 1.0 |  |  |
| 遠東商銀 | success | 115年11月 | 1.0 | 是 |  |

抓取合計約 29.0 秒（循序）。

## 回寫各階段耗時

| 階段 | 秒數 |
|---|---|
| write_month_block | 2.2 |
| bank_bureau_backfill | 3.7 |
| market_total | 5.1 |
| jcic_avg_cards | 6.0 |
| annual_sync | 2.3 |
| verification | 1.8 |
| percent_audit | 2.0 |
| total | 23.2 |

- 銀行局 backfill：子程序 3.7 秒，處理 1 個月份，動作 ['skip_missing_banks']
- 市場總計：子程序 5.1 秒，處理 2 個月份，動作 ['latest_month_update', 'skip_source_unavailable']
  - 來源已下架或尚未發布、無法回補的月份：[202504]（舊月份屬已知永久缺口，最新月等下月再補）
- JCIC：子程序 6.0 秒，處理 0 個月份，動作 []，最新可用 115年07月

## 驗證與稽核

- verification：ok，驗證 1 家，mismatch 0 格，percent_anomalies 0 格
- percent_audit：0 格異常

警告：
- 以下銀行資料月份與目標月 115年12月 不符，已跳過（留待 backfill 補正確月份）：中信(115年06月), 富邦(115年11月), 國泰(115年11月), 玉山(115年11月), 台新(115年11月), 星展(115年11月), 永豐(115年11月), 第一(115年11月), 遠東(115年11月)
- 銀行局 backfill: 115年12月 銀行局 ZIP 尚未發布或無法取得，略過：BadZipFile: https://www.fsc.gov.tw/userfiles/file/11512_%E4%BF%A1%E7%94%A8%E5%8D%A1%E9%87%8D%E8%A6%81%E8%B3%87%E8%A8%8A%E6%8F%AD%E9%9C%B2.zip: 內容看起來是 HTML，不是 ZIP，可能是下載到錯誤頁或另存了網頁內容

## Token 與成本

本次未使用 Claude token（GitHub Actions 執行），或未提供開始／結束兩筆用量快照。

## 檢討與建議

- 聯邦銀行 狀態 failed：<urlopen error [Errno 111] Connection refused>。
- 聯邦銀行 需要補跑一次才成功，若連續數月如此，優先修這支爬蟲。
- 遠東商銀 需要補跑一次才成功，若連續數月如此，優先修這支爬蟲。
- 各行資料月不一致 ['115年06月', '115年11月', '115年12月']：落後的銀行由 backfill 之後補，屬正常，但 PR 要註明。


---
PR：https://github.com/grace310368/credit-card-disclosure-v2/pull/9
