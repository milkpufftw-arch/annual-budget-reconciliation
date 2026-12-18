# 年度方案經費管理與會計勾稽助手 v0.4.0

可攜式 Agent Skill 指引及合成 Excel 公式參考產生器，非獨立帳務服務。主檔 SKILL.md，references/ 存放工作簿欄位、會計勾稽及驗收規格。

## 使用方式
在支援 Skill 的 AI 宿主啟用本指引。需有檔案解析、Excel 編修及已授權的 Google Drive 工具。只有附件時可先建立本機成果。

- 初始化：提供年度計畫書或根資料夾連結，依服務內容及核定預算建立年度總表、子案分頁及方案設定。
- 更新：完整遍歷既有原始單據，增量匯入，依設定處理原始單據及會計帳列。
- 勾稽：比較最新適用會計帳與社工端資料，產出五類結果與人工處理事項。
- 完整執行：初始化／更新後進行勾稽，獲授權時回存兩份主檔。

## v0.2 重點
實際子案分頁、訪視交通費獨立、掃描 PDF 逐頁影像備援、批次匯入、方案級支付與分攤規則、雙執行來源防重、勾稽五類結果、回存及歷史備份。舊版遷移先備份並保留人工確認及交易識別。

## v0.3 重點
新增勻支規則與群組、四層級經費執行、八類多重警示、正式核准調整及 v0.2 無損遷移；未明確規則不推定允許。詳見 [勻支管理規則](references/budget-transfer-rules.md)。

## 文件
- [核心指引](SKILL.md)
- [工作簿規格](references/workbook-schema.md)
- [勾稽規則](references/reconciliation-rules.md)
- [驗收案例](references/acceptance-tests.md)

目前是試用版，真實雲端端到端、任意舊版遷移、Microsoft Excel 桌面及正式核准驗收尚待執行，未設定定期執行。使用者需授權雲端讀寫。請先讀 AGENTS.md、PROJECT_STATUS.md 及 CHANGELOG.md。禁止提交真實單據、會計帳及個資至 GitHub。

## v0.4 自主設定操作
1. 開啟年度預算執行 Excel，切到第二頁「方案設定」。黃色為可編輯設定，公式及原核定／歷史資料鎖定。
2. 修改已確認勻支群組、限額及管理警示參考值，確認年度、子案、群組及項目連動。設定異動紀錄需手動填寫。
3. 若改付款、資金分攤、資料來源或會計條件，要求 Skill 先產出影響分析，必要時重新讀取資料及勾稽；不自動覆寫歷史。
4. 勻支核准後記錄正式核准依據與生效日期。候選額不是有效預算。

參考實作及已知限制：[集中設定與公式連動](references/centralized-settings.md)。合成測試執行：在有 @oai/artifact-tool 的 Node 環境，以 `node scripts/build-workbook.mjs --demo demo.xlsx` 生成模型，`python scripts/protect-xlsx.py demo.xlsx` 設定保護，`node scripts/test-live.mjs demo.xlsx results.json` 逐組修改設定並重算（實測15組52斷言），`python scripts/test-workbook.py demo.xlsx` 可另用 LibreOffice 驗收；openpyxl 僅用於讀回斷言。實際資料須先確認正規化映射並保留原檔，不得把合成樣本當成實際資料。沒有相容宿主時按規格實作並重新驗證。

遷移前可使用 `python scripts/migration-audit.py old.xlsx candidate.xlsx mapping.json backup-directory` 進行明確欄位映射的備份與資料一致性檢查。稽核不是自動轉換，不可省略其他人工資料及公式查核。
