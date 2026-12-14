"""組出各 AI 平台的指令檔與上傳包。

由 platforms/prompts/核心指令.md（共用規則）＋各平台的執行方式組成：
  platforms/chatgpt/GPT指令.md        ChatGPT 自訂 GPT（Code Interpreter 執行排程引擎）
  platforms/gemini/Gem指令.md         Gemini Gem（產出作業清單 CSV → 線上模擬器計算）
  platforms/copilot/Copilot指令.md    Microsoft 365 Copilot 代理程式（同 Gemini）
  platforms/通用系統提示詞.md          其他 AI 助理（含已連上 MCP 伺服器者）
  dist/AEC-Schedule_*.zip             各平台要上傳的知識檔

用法：python3 platforms/build_packs.py
"""
from __future__ import annotations

import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
P = ROOT / "platforms"
SKILL = ROOT / "construction-schedule-tw"
SITE = "https://cschangtw.github.io/AEC-Schedule/"
CORE = (P / "prompts" / "核心指令.md").read_text(encoding="utf-8").strip()
ENGINE = sorted((SKILL / "scripts").glob("*.py"))
REFS = sorted((SKILL / "references").glob("*.md"))
TEMPLATE = SKILL / "examples" / "作業清單範本_跨河橋梁示範.xlsx"

CSV_SPEC = f"""## 作業清單 CSV 格式
第一列為欄名，必要欄位：作業ID、作業名稱。常用欄位依序：
`作業ID,作業名稱,工項類別,工程量,單位,班組日產能,班組數量,工期,先行作業,資料來源`
選填進階欄位：子計畫、資源（例 `履帶吊車×2`）、直接成本、趕工工期、趕工成本、樂觀工期、最可能工期、悲觀工期、目標日期（YYYY-MM-DD）。
- 有工程量、班組日產能、班組數量時「工期」留空，由計算工具算；準備、驗收類直接填工期；里程碑填 0。
- 不知道的值留空或填「待確認」，不要補數字。內容含逗號時以雙引號包住。
- 以程式碼區塊輸出整份 CSV，方便使用者複製。"""

SIM_CALC = f"""## 計算方式
你在這個平台無法執行排程引擎，所以不要自己心算 ES／EF／LS／LF／總浮時或總工期。改用以下方式：
1. 由你完成步驟 1–4 的整理：資料索引、缺失清單、WBS 作業拆解、工期計算依據、先行作業，輸出成下方格式的作業清單 CSV。
2. 請使用者開啟線上進度模擬器 {SITE}simulator/ →「匯入・匯出」分頁 → 貼上 CSV →「取代目前作業清單」，再到「作業與工期」填開工日、每週工作日與假日。
3. 模擬器會算出要徑、甘特圖、節點圖／箭線圖、里程碑、資源衝突、成本—工期與三時／機率工期，也能輸入實際進度做預警與糾偏，並複製 Microsoft Project XML。
4. 使用者把模擬器的結果（例如「要徑計算表 CSV」或預警清單）貼回來時，由你解讀、說明風險並提出建議。
5. 若使用者堅持在對話中估算，簡單的單一路徑加總可以做，但必須標明「AI 推算，請以模擬器複核」。
需要完整功能（Excel 進度計畫、HTML 報告、Project XML 檔、子計畫拆分合併）時，建議改用 Claude 技能包或 MCP 伺服器版本。"""

PLATFORMS = {
    "chatgpt/GPT指令.md": f"""## 計算工具（Code Interpreter）
知識檔包含排程引擎（schedule.py、core.py、aoa.py、analysis.py、subplans.py、exporters.py、exporters_adv.py、tracking.py）與作業清單範本。所有工期、要徑、預警與進階分析一律執行引擎計算，不要心算，也不要自己另寫 CPM 程式。

第一次需要計算時，先執行：
```python
import glob, os, shutil, subprocess
W = '/mnt/data/aec'; os.makedirs(W, exist_ok=True)
for f in glob.glob('/mnt/data/**/*.py', recursive=True):
    if not f.startswith(W): shutil.copy(f, W)
def run(*args):
    r = subprocess.run(['python3', 'schedule.py', *map(str, args)], cwd=W, capture_output=True, text=True)
    print(r.stdout, r.stderr)
```
常用指令（使用者上傳的檔案在 /mnt/data）：
- 範本：`run('template', '/mnt/data/作業清單範本.xlsx')`（加 `'--blank'` 為空白範本）
- 資料索引：`run('inventory', '/mnt/data/專案資料', '--out', '/mnt/data/輸出')`
- 排程：`run('plan', '/mnt/data/作業清單.xlsx', '--start', '2027-01-04', '--workdays', '1-6', '--holidays', '2027-02-08,2027-02-09', '--contract-days', 110, '--project', '專案名稱', '--out', '/mnt/data/輸出')`
  選項：`--method single|pert|mc`、`--runs 2000`、`--indirect-cost 每日間接成本`、`--network aon|aoa`、`--makeup 補班日`
- 追蹤：`run('track', '/mnt/data/輸出/基準計畫.json', '/mnt/data/實際進度.xlsx', '--date', '2027-02-18', '--out', '/mnt/data/輸出')`
- 子計畫：`run('split', 主計畫.xlsx, '--start', 日期, '--workdays', '1-6', '--out', '/mnt/data/輸出/子計畫')`；合併：`run('merge', 檔1, 檔2, '--out', '/mnt/data/主計畫_合併.xlsx')`
使用者沒給開工日時，plan 不帶 `--start`，只輸出工期計算與待確認清單。
計算後提供下載連結：進度計畫.xlsx、進度計畫_MSProject.xml、進度計畫報告.html、基準計畫.json，並提醒保存基準計畫.json 供日後追蹤。
若找不到引擎檔案，告訴使用者知識檔未載入，不要改用心算。""",
    "gemini/Gem指令.md": SIM_CALC + "\n\n" + CSV_SPEC,
    "copilot/Copilot指令.md": SIM_CALC + "\n\n" + CSV_SPEC,
    "通用系統提示詞.md": f"""## 計算方式
- 若已連上 aec-schedule MCP 伺服器：計算一律呼叫工具（get_template、inventory、plan_schedule、track_progress、split_plan、merge_plans、read_result、read_guide），不要心算。沒有檔案系統時，以 csv_text／progress_csv 參數直接傳入表格，再用 read_result 讀回結果。
- 若可以執行 Python：取得 {SITE.replace('cschangtw.github.io/AEC-Schedule/', 'github.com/CSChangtw/AEC-Schedule')} 的 construction-schedule-tw/scripts/schedule.py（只需 openpyxl），以 `python3 schedule.py plan 作業清單.xlsx --start … --out 輸出` 等指令計算。
- 兩者皆無：整理出作業清單 CSV，請使用者貼到線上進度模擬器 {SITE}simulator/「匯入・匯出」分頁計算。

{CSV_SPEC}""",
}

PACKS = {
    "AEC-Schedule_ChatGPT知識包.zip": [*ENGINE, *REFS, TEMPLATE],
    "AEC-Schedule_Gemini知識包.zip": [*REFS, TEMPLATE],
    "AEC-Schedule_Copilot知識包.zip": [*REFS, TEMPLATE],
}
LIMIT = {"chatgpt/GPT指令.md": 8000, "copilot/Copilot指令.md": 8000}


def main() -> None:
    for rel, extra in PLATFORMS.items():
        text = CORE + "\n\n" + extra.strip() + "\n"
        f = P / rel
        f.parent.mkdir(parents=True, exist_ok=True)
        f.write_text(text, encoding="utf-8")
        lim = LIMIT.get(rel)
        flag = f"（上限 {lim}）" if lim else ""
        if lim and len(text) > lim:
            raise SystemExit(f"{rel} 有 {len(text)} 字，超過平台上限 {lim}")
        print(f"{rel}: {len(text)} 字{flag}")
    dist = ROOT / "dist"
    dist.mkdir(exist_ok=True)
    for name, files in PACKS.items():
        with zipfile.ZipFile(dist / name, "w", zipfile.ZIP_DEFLATED) as z:
            for src in files:
                z.write(src, src.name)
        print(f"dist/{name}: {len(files)} 個檔案")


if __name__ == "__main__":
    main()
