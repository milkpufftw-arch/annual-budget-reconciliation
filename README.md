# 年度方案經費管理與會計勾稽助手 v0.1

這是可攜式 Agent Skill 指引套件，不是獨立程式或已安裝的外掛。主檔 SKILL.md；references 存放欄位及勾稽規則。解壓後將 annual-budget-reconciliation 整個資料夾放入所使用 AI 工具支援的 skills 目錄，或依該工具的匯入介面操作。需要該宿主提供檔案解析、試算表操作、Google Drive 授權及排程（如需定期執行）。

啟用範例：
- 使用 annual-budget-reconciliation 初始化年度經費管理。計畫書：[附件]，根資料夾：[連結]。
- 使用 annual-budget-reconciliation 更新此方案原始單據並進行會計勾稽：[資料夾連結]。
- 使用 annual-budget-reconciliation 只核對最新會計明細帳：[資料夾連結]。

版本狀態：v0.1 指引草案，已建立 ZIP、欄位及驗收情境。尚未使用真實計畫書、單據、會計明細帳或已授權雲端資料夾做端到端測試；未設定排程，未安裝於任何帳號。實際使用前確認會計帳格式、資金分攤規則、主要工作簿格式、資料夾及權限。

## 開發與交接

請先讀 AGENTS.md、PROJECT_STATUS.md、CHANGELOG.md。僅使用合成或去識別資料測試，不將真實單據、會計帳或個資提交至 GitHub。此版本只包含指引與規格，並無獨立 API 或自動執行服務。
