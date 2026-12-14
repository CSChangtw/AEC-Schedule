# AEC-Schedule｜工程進度規劃助理（繁體中文）

這是 Claude 的 Agent 技能：從施工資料一路做到可管控的進度計畫。

1. **施工資料整理**：產出資料索引表、缺失資訊清單、來源追溯表
2. **WBS 作業拆解**：依專業／區域劃分工項類別，每項作業給唯一 ID
3. **工程量與工期計算**：工期 = 工程量 ÷（班組日產能 × 班組數量）
4. **從屬關係與要徑**：支援 FS／SS／FF／SF 與搭接，計算 ES／EF／LS／LF／TF
5. **甘特圖與網路圖**：產出 Excel、Microsoft Project XML、HTML 報告
6. **進度追蹤與糾偏**：偏差分析、高／中／低預警、三種糾偏方案比較

進階分析（有資料才做）：

| 功能 | 說明 |
|---|---|
| 箭線圖(AOA／ADM) | 由從屬關係自動轉換，時標繪製；虛作業自動合併；SS／FF／SF 以時距箭線表示；附事件表（ET／LT）與作業表 |
| 里程碑工期與要徑 | 累計工期、預計日期、對目標日期的餘裕，以及控制里程碑日期的作業鏈 |
| 主計畫／子計畫 | `split` 依「子計畫」欄拆成子計畫檔（含介面作業），`merge` 把多個子計畫合併回主計畫 |
| 共用資源調度 | 機具每日負荷、超用期間、有浮時可調度的工項與可移動範圍、資源平衡建議 |
| 成本—工期 | 依成本斜率逐日趕工，分別列出最低總成本工期與最短工期，以及各自的要徑 |
| 工期估計方法 | 單時、三時（PERT，含完工機率）、機率工時（蒙地卡羅 P50／P80／P90、要徑指標） |

原則：沒有依據的資料一律標記「待確認」，不自行補造工程量、產能或開工日期。

## Agent 首頁

**https://cschangtw.github.io/AEC-Schedule/** （不需登入）

首頁介紹 Agent 的功能、六步流程、進階分析與部署平台，並提供下列入口：

| 入口 | 網址 |
|---|---|
| 進度模擬器 | https://cschangtw.github.io/AEC-Schedule/simulator/ |
| 示範報告 | https://cschangtw.github.io/AEC-Schedule/reports/ |
| 設計、部署及操作手冊 | https://cschangtw.github.io/AEC-Schedule/manual.html |
| 技能包與各平台知識包下載 | 首頁「部署到你慣用的 AI 助理」表格 |

![Agent 首頁（桌機）](docs/screenshots/17_Agent首頁.png)

<img src="docs/screenshots/18_Agent首頁_手機.png" alt="Agent 首頁（手機）" width="260">

首頁原始檔在 `platforms/web/home.html`，網站由 `platforms/web/build_site.sh` 組出、GitHub Actions 自動發布。

## 使用手冊

《工程進度管理系統 Agent 設計、部署及操作手冊》：`docs/工程進度管理系統Agent手冊.html`（單一 HTML 檔，圖片內嵌，可離線開啟），線上版 https://cschangtw.github.io/AEC-Schedule/manual.html 。手冊原稿在 `docs/manual/`，修改後執行 `python3 docs/manual/build.py` 重新產生。

## 部署到其他平台

| 平台 | 怎麼用 |
|---|---|
| Claude（網頁、App、Claude Code） | 上傳 `dist/construction-schedule-tw.skill`，或把 `construction-schedule-tw/` 放到 `~/.claude/skills/` |
| Claude Desktop、Cursor、VS Code Copilot、Gemini CLI、Codex、ChatGPT 開發者模式 | 連接 MCP 伺服器 `platforms/mcp/server.py`，設定見 [platforms/mcp/README.md](platforms/mcp/README.md) |
| ChatGPT 自訂 GPT | 指令 `platforms/chatgpt/GPT指令.md`＋知識包 `dist/AEC-Schedule_ChatGPT知識包.zip`，開啟 Code Interpreter |
| Gemini Gem、Microsoft 365 Copilot | 指令 `platforms/gemini/`、`platforms/copilot/`；計算交給線上模擬器 |
| 任何瀏覽器（不需登入） | 線上模擬器 https://cschangtw.github.io/AEC-Schedule/simulator/ （GitHub Pages；也可部署到 Netlify、Vercel 或公司內部伺服器） |

各平台的完整步驟與驗證狀態見 [platforms/README.md](platforms/README.md)。

## 線上執行模擬

線上模擬器（不需登入）：https://cschangtw.github.io/AEC-Schedule/simulator/ 。其他入口見上方「Agent 首頁」。

在 Claude.ai 上開啟「跨河橋梁進度模擬」：https://claude.ai/artifact/3v4CaLXsW9EhU3R2W6QJbR
（目前為擁有者私人頁面，可在頁面右上角的分享選單開放給他人）

- 拖動模擬日或按「播放」，橋梁立面圖依進度逐步施工；可切換「基準計畫／實際＋預測」
- 編輯作業、工程量、產能與從屬關係，工期與要徑即時重算
- 輸入實際進度，產生預警分級與三種糾偏方案比較
- 「要徑・甘特圖・網路圖」分頁可用切換鍵在節點圖(AON／PDM)與箭線圖(AOA／ADM)之間切換
- 「進階分析」分頁：里程碑要徑、子計畫檢視、共用機具衝突與資源平衡、成本—工期趕工分析、單時／三時／機率工期估計
- 「匯入・匯出」分頁：貼上 CSV 或 Excel 表格匯入作業清單；複製 Microsoft Project XML（依子計畫→工項類別分層）與 CSV

同一頁面的原始檔在 `simulator/index.html`，可直接用瀏覽器開啟。

### 模擬器畫面

**施工中（基準計畫，第 62 工作日）**：預力梁吊裝中，橘色為施工中構件
![模擬器：施工中](docs/screenshots/7_模擬器_施工中.png)

**實際＋預測模式，第 108 工作日完工通車**：依 2/18 實際進度，預測完工延至 2027-05-08
![模擬器：預測完工](docs/screenshots/8_模擬器_預測完工.png)

**進度追蹤與糾偏**：預警清單與三種糾偏方案的總工期比較
![模擬器：追蹤與糾偏](docs/screenshots/9_模擬器_追蹤與糾偏.png)

**作業編輯**：修改工程量、產能、班組或從屬關係，工期與要徑即時重算
![模擬器：作業編輯](docs/screenshots/10_模擬器_作業編輯.png)

**施工網路圖：節點圖／箭線圖切換**：在「要徑・甘特圖・網路圖」分頁上方按鍵切換表示法

節點圖(AON／PDM)：
![模擬器：AON 網路圖](docs/screenshots/16_模擬器_AON網路圖.png)

箭線圖(AOA／ADM)，時標：事件 ET／LT、虛作業與搭接箭線，菱形為里程碑
![模擬器：AOA 網路圖](docs/screenshots/12_模擬器_AOA網路圖.png)

**共用資源與可調度工項**：履帶吊車第 60–64 天超用，引道工程有 17 天浮時，延後 5 天即可解決
![模擬器：資源調度](docs/screenshots/13_模擬器_資源調度.png)

**成本與工期**：最低總成本 100 天、最短工期 86 天，以及各自的要徑
![模擬器：成本工期](docs/screenshots/14_模擬器_成本工期.png)

**機率工時（蒙地卡羅）**：PERT 三時估計與 2000 次模擬的工期分佈、合約內完工機率
![模擬器：機率工時](docs/screenshots/15_模擬器_機率工時.png)

**手機版**

<img src="docs/screenshots/11_模擬器_手機.png" alt="模擬器：手機版" width="320">


## 模擬畫面

以下為「跨河橋梁 120 m」示範的操作畫面。畫面 1–4 是對話流程示意（技能裝進 Claude 後，實際介面為 Claude 對話視窗），數值與工具實際算出的結果一致；畫面 5–6 為工具實際產出的報告。

### 1. 施工資料整理：資料索引表與缺失資訊清單
![施工資料整理](docs/screenshots/1_資料整理.png)

### 2. WBS 作業拆解與工期計算
![WBS 與工期計算](docs/screenshots/2_WBS與工期計算.png)

### 3. 要徑與進度計畫：總工期 103 日、甘特圖、匯出檔案
![要徑與計畫](docs/screenshots/3_要徑與計畫.png)

### 4. 進度追蹤與糾偏：預警分級、累計進度、方案比較
![進度追蹤與糾偏](docs/screenshots/4_進度追蹤與糾偏.png)

### 5. 產出報告：進度計畫報告（`examples/進度計畫報告.html`）
![進度計畫報告](docs/screenshots/5_計畫報告.png)

### 6. 產出報告：進度預警報告（`examples/進度預警報告.html`）
![進度預警報告](docs/screenshots/6_預警報告.png)

## 目錄

```
construction-schedule-tw/     技能本體
├─ SKILL.md                   Agent 工作流程與規則
├─ scripts/schedule.py        命令列工具（template／inventory／plan／split／merge／track）
├─ scripts/aoa.py             箭線圖轉換與繪製
├─ scripts/analysis.py        里程碑、資源、成本工期、PERT／蒙地卡羅
├─ scripts/subplans.py        主計畫拆分與子計畫合併
├─ references/                各步驟作業指引
└─ examples/                  跨河橋梁 120 m 示範成果（含 機率工時/、子計畫/）
dist/construction-schedule-tw.skill   打包好的技能檔
docs/screenshots/                     模擬畫面
simulator/index.html                  互動模擬器（單一網頁）
```

## 安裝

- **Claude 網頁版或 App**：到「設定 → 功能 → 技能」，上傳 `dist/construction-schedule-tw.skill`
- **Claude Code**：把 `construction-schedule-tw/` 複製到 `~/.claude/skills/`

## 直接使用命令列

需要 Python 3.9 以上，以及 `openpyxl`（`pip install openpyxl`）。

```bash
cd construction-schedule-tw/scripts
python3 schedule.py template 範本.xlsx
python3 schedule.py plan 範本.xlsx --start 2027-01-04 --workdays 1-6 --contract-days 110 \
        --indirect-cost 18 --project "跨河橋梁新建工程（120m）" --out 輸出
python3 schedule.py plan 範本.xlsx --start 2027-01-04 --workdays 1-6 --contract-days 110 \
        --indirect-cost 18 --method mc --out 輸出_機率        # single／pert／mc
python3 schedule.py split 範本.xlsx --start 2027-01-04 --workdays 1-6 --out 輸出/子計畫
python3 schedule.py merge 輸出/子計畫/*.xlsx --out 主計畫_合併.xlsx
python3 schedule.py track 輸出/基準計畫.json 範本.xlsx --date 2027-02-18 --out 輸出
```

## 示範案例：跨河橋梁 120 m

| 項目 | 內容 |
|---|---|
| 結構 | 3 跨 × 40 m 預力 I 型梁，2 座橋台、2 座河中橋墩，全套管基樁 36 支 |
| 規模 | 14 項作業（含 2 個里程碑）、5 個工項類別、3 個子計畫 |
| 排程 | 總工期 103 個工作日（合約 110 日）<br>要徑：A→B→C→D→E→N→G→H→J→K→L→M |
| AOA | 17 個事件、12 條作業箭線、9 條虛作業／時距箭線（含預鑄梁 F 的最早開始日限制） |
| 里程碑 | 下部結構完成：第 59 工作日（2027-03-12），目標 03-15，餘裕 2 日<br>通車移交：第 103 工作日（2027-05-03），目標 05-11，餘裕 7 日 |
| 資源 | 履帶吊車第 60–64 日需 3 台、可用 2 台：吊裝 G 在要徑上，引道 I 有 17 日浮時，延後 5 日即可，不影響總工期 |
| 成本 | 每日間接成本 18 萬元時，最低總成本工期 100 日（趕工 J 3 日）；最短工期 86 日 |
| 機率 | PERT：TE 106.3 日、σ 3.43，110 日內完工機率 85.7%<br>蒙地卡羅 2000 次：P50 106.5、P80 109.6、P90 111.2 日，110 日內完工機率 82.8% |
| 追蹤 | 第 40 個工作日時，基樁進度落後 33 個百分點，預測總工期延長為 108 日<br>增派班組可縮回 104 日 |

示範數值僅供操作練習，實際專案請依契約與設計文件填寫。
