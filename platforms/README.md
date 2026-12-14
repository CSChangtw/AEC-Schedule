# 部署到其他平台

工程進度規劃助理除了 Claude 技能包，也可以部署到下列平台。各版本共用同一份規則（`prompts/核心指令.md`：用詞固定、不補造資料、六步流程），差別在「計算由誰執行」。

| 平台 | 計算方式 | 完整度 | 要用的檔案 |
|---|---|---|---|
| Claude（網頁、App、Claude Code） | 技能包內的排程引擎 | 完整 | `dist/construction-schedule-tw.skill` |
| 支援 MCP 的 AI 助理：Claude Desktop、Cursor、VS Code Copilot、Gemini CLI、Codex、ChatGPT 開發者模式 | MCP 伺服器呼叫排程引擎 | 完整 | `mcp/`（見 [mcp/README.md](mcp/README.md)） |
| ChatGPT 自訂 GPT | Code Interpreter 執行排程引擎 | 完整（檔案由 ChatGPT 提供下載） | `chatgpt/GPT指令.md`＋`dist/AEC-Schedule_ChatGPT知識包.zip` |
| Gemini Gem | Gem 整理作業清單，貼到線上模擬器計算 | 資料整理＋模擬器 | `gemini/Gem指令.md`＋`dist/AEC-Schedule_Gemini知識包.zip` |
| Microsoft 365 Copilot 代理程式 | 同 Gemini | 資料整理＋模擬器 | `copilot/Copilot指令.md`＋`dist/AEC-Schedule_Copilot知識包.zip` |
| 任何瀏覽器（不需登入） | 線上進度模擬器 | 模擬器功能 | https://cschangtw.github.io/AEC-Schedule/simulator/ |
| 其他 AI 助理 | 視平台能力 | — | `通用系統提示詞.md` |

## ChatGPT 自訂 GPT

1. ChatGPT →「探索 GPT」→「建立」→「設定」。
2. 名稱填「工程進度規劃助理」；「指示」貼上 `chatgpt/GPT指令.md` 全文。
3. 解壓 `dist/AEC-Schedule_ChatGPT知識包.zip`，把 15 個檔案全部上傳到「知識」（8 個 .py 排程引擎、6 份作業指引、作業清單範本）。
4. 「功能」勾選「程式碼直譯器與資料分析」（Code Interpreter）。
5. 建議的對話開場：「用跨河橋梁示範排一次進度計畫」「幫我把這份工程量清單排成施工進度」「這是本週實際進度，幫我做預警」。

GPT 會在 ChatGPT 的沙箱裡執行排程引擎，產出 Excel、Project XML、HTML 報告供下載。引擎只需要 `openpyxl`，ChatGPT 沙箱已內建。

## Gemini Gem

1. Gemini →「Gem 管理工具」→「新增 Gem」。
2. 「指示」貼上 `gemini/Gem指令.md` 全文。
3. 「知識」上傳 `dist/AEC-Schedule_Gemini知識包.zip` 解壓後的 7 個檔案（作業指引與範本）。

Gem 無法執行排程引擎，所以它負責資料整理、WBS 拆解與工期依據，並輸出作業清單 CSV；使用者把 CSV 貼到線上模擬器的「匯入・匯出」分頁計算要徑與甘特圖。需要完整功能時，請用 Gemini CLI 連 MCP 伺服器。

## Microsoft 365 Copilot 代理程式

1. Microsoft 365 Copilot →「建立代理程式」（或 Copilot Studio）→「設定」。
2. 「指示」貼上 `copilot/Copilot指令.md` 全文（8000 字以內）。
3. 「知識」加入 `dist/AEC-Schedule_Copilot知識包.zip` 解壓後的檔案（放在 OneDrive／SharePoint 再引用）。

運作方式與 Gemini Gem 相同。GitHub Copilot 請改用 VS Code 的 MCP 設定，可取得完整功能。

## 線上模擬器（網站託管）

模擬器是單一 HTML 檔，不需要伺服器程式。`web/build_site.sh` 會組出 `_site/`：根目錄是 Agent 首頁，`/simulator/` 是模擬器，`/reports/` 是三份示範報告，`/manual.html` 是手冊，`/downloads/` 放技能包與知識包。

### GitHub Pages（已設定自動發布）
`.github/workflows/pages.yml` 會在 `main` 有變更時自動發布到 https://cschangtw.github.io/AEC-Schedule/ ：首頁為 Agent 介紹，模擬器在 `simulator/`、示範報告在 `reports/`、手冊在 `manual.html`，技能包與知識包可在首頁下載。
第一次使用要在 GitHub 開啟一次：repo「Settings → Pages → Build and deployment → Source」選「GitHub Actions」，再到「Actions」分頁重新執行「發布 Agent 網站到 GitHub Pages」。

### Netlify
「Add new site → Import an existing project」選這個 repo，設定會自動讀取 `netlify.toml`，不用另外填。

### Vercel
「Add New → Project」匯入這個 repo，設定會自動讀取 `vercel.json`（Framework Preset 選 Other）。

### 公司內部伺服器
```bash
bash platforms/web/build_site.sh /var/www/aec-schedule
```
把該資料夾交給 IIS、Nginx 或 Apache 當靜態網站即可。只想在自己電腦試用：`cd _site && python3 -m http.server 8080`，再開 http://localhost:8080 。
模擬器會從 Google Fonts 載入字型；內網連不到時會自動改用系統字型，功能不受影響。

## 更新指令檔與上傳包

修改 `prompts/核心指令.md` 或排程引擎後，執行下列指令重新產生各平台指令檔與 `dist/` 的上傳包（會檢查 GPT 與 Copilot 的 8000 字上限）：
```bash
python3 platforms/build_packs.py
```

## 驗證狀態

- 已測：MCP 伺服器（stdio 與 HTTP，見 mcp/README.md）；ChatGPT 知識包在模擬的 `/mnt/data` 環境照 GPT 指令執行，排程與追蹤結果與命令列一致；模擬器的 CSV 匯入（含引號、Tab 分隔、缺欄、重複作業ID）；網站組建腳本。
- 未實機測試：ChatGPT、Gemini、Microsoft 365 Copilot 的建立流程與介面名稱、Netlify、Vercel，以及 GitHub Pages 首次發布（需要你在 repo 設定中開啟）。
