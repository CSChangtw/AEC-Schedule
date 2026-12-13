# AEC-Schedule｜工程進度規劃助理（繁體中文）

這是 Claude 的 Agent 技能：從施工資料一路做到可管控的進度計畫。

1. **施工資料整理**：產出資料索引表、缺失資訊清單、來源追溯表
2. **WBS 任務拆解**：依專業／區域分工作包，每項任務給唯一 ID
3. **工程量與工期計算**：工期 = 工程量 ÷（班組日產能 × 班組數量）
4. **邏輯關係與關鍵線路**：支援 FS／SS／FF／SF 與搭接，計算 ES／EF／LS／LF／TF
5. **橫道圖與網路圖**：產出 Excel、Microsoft Project XML、HTML 報告
6. **進度追蹤與糾偏**：偏差分析、高／中／低預警、三種糾偏方案比較

原則：沒有依據的資料一律標記「待確認」，不自行補造工程量、產能或開工日期。

## 線上執行模擬

在 Claude.ai 上開啟「跨河橋梁進度模擬」：https://claude.ai/artifact/3v4CaLXsW9EhU3R2W6QJbR
（目前為擁有者私人頁面，可在頁面右上角的分享選單開放給他人）

- 拖動模擬日或按「播放」，橋梁立面圖依進度逐步施工；可切換「基準計畫／實際＋預測」
- 編輯任務、工程量、產能與緊前關係，工期與關鍵線路即時重算
- 輸入實際進度，產生預警分級與三種糾偏方案比較
- 複製 Microsoft Project XML 與 CSV

同一頁面的原始檔在 `simulator/index.html`，可直接用瀏覽器開啟。

### 模擬器畫面

**施工中（基準計畫，第 62 工作日）**：預力梁吊裝中，橘色為施工中構件
![模擬器：施工中](docs/screenshots/7_模擬器_施工中.png)

**實際＋預測模式，第 108 工作日完工通車**：依 2/18 實際進度，預測完工延至 2027-05-08
![模擬器：預測完工](docs/screenshots/8_模擬器_預測完工.png)

**進度追蹤與糾偏**：預警清單與三種糾偏方案的總工期比較
![模擬器：追蹤與糾偏](docs/screenshots/9_模擬器_追蹤與糾偏.png)

**任務編輯**：修改工程量、產能、班組或緊前關係，工期與關鍵線路即時重算
![模擬器：任務編輯](docs/screenshots/10_模擬器_任務編輯.png)

**手機版**

<img src="docs/screenshots/11_模擬器_手機.png" alt="模擬器：手機版" width="320">


## 模擬畫面

以下為「跨河橋梁 120 m」示範的操作畫面。畫面 1–4 是對話流程示意（技能裝進 Claude 後，實際介面為 Claude 對話視窗），數值與工具實際算出的結果一致；畫面 5–6 為工具實際產出的報告。

### 1. 施工資料整理：資料索引表與缺失資訊清單
![施工資料整理](docs/screenshots/1_資料整理.png)

### 2. WBS 任務拆解與工期計算
![WBS 與工期計算](docs/screenshots/2_WBS與工期計算.png)

### 3. 關鍵線路與進度計畫：總工期 103 日、橫道圖、匯出檔案
![關鍵線路與計畫](docs/screenshots/3_關鍵線路與計畫.png)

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
├─ scripts/schedule.py        命令列工具（template／inventory／plan／track）
├─ references/                各步驟作業指引
└─ examples/                  跨河橋梁 120 m 示範成果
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
        --project "跨河橋梁新建工程（120m）" --out 輸出
python3 schedule.py track 輸出/基準計畫.json 範本.xlsx --date 2027-02-18 --out 輸出
```

## 示範案例：跨河橋梁 120 m

| 項目 | 內容 |
|---|---|
| 結構 | 3 跨 × 40 m 預力 I 型梁，2 座橋台、2 座河中橋墩，全套管基樁 36 支 |
| 規模 | 13 項任務、5 個工作包 |
| 排程 | 總工期 103 個工作日（合約 110 日）<br>關鍵線路：A→B→C→D→E→G→H→J→K→L→M |
| 追蹤 | 第 40 個工作日時，基樁進度落後 33 個百分點，預測總工期延長為 108 日<br>增派班組可縮回 104 日 |

示範數值僅供操作練習，實際專案請依契約與設計文件填寫。
