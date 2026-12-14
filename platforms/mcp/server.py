"""工程進度規劃助理 — MCP 伺服器

把 construction-schedule-tw/scripts/schedule.py 的六個指令包成 MCP 工具，
讓支援 MCP 的 AI 助理（Claude Desktop、Claude Code、Cursor、VS Code Copilot、
Gemini CLI、ChatGPT 開發者模式等）都能呼叫同一套排程引擎。

執行：
  python server.py                 # stdio（本機桌面 App／編輯器）
  python server.py --http          # Streamable HTTP（遠端連線，如 ChatGPT）
                                   # 預設 http://127.0.0.1:8000/mcp
環境變數：
  AEC_SCHEDULE_WORKDIR   輸出根目錄（預設 ~/AEC-Schedule-輸出）
  AEC_SCHEDULE_SANDBOX   設為 1 時，只允許讀寫輸出根目錄內的檔案（--http 模式自動開啟）
  AEC_SCHEDULE_TOKEN     --http 模式的存取權杖；設定後用戶端須帶 Authorization: Bearer <token>
  HOST／PORT             --http 模式的監聽位址（預設 127.0.0.1:8000）
  ALLOWED_HOSTS          --http 模式對外網域（逗號分隔），部署在反向代理後方時設定
"""
from __future__ import annotations

import datetime as dt
import os
import re
import subprocess
import sys
from pathlib import Path

try:
    from mcp.server.mcpserver import MCPServer  # mcp 2.x
    from mcp.server.mcpserver.exceptions import ToolError
except ImportError:  # mcp 1.x
    from mcp.server.fastmcp import FastMCP as MCPServer
    from mcp.server.fastmcp.exceptions import ToolError

ROOT = Path(__file__).resolve().parents[2]
SKILL = ROOT / "construction-schedule-tw"
SCRIPT = SKILL / "scripts" / "schedule.py"
REFS = SKILL / "references"
WORKDIR = Path(os.environ.get("AEC_SCHEDULE_WORKDIR", Path.home() / "AEC-Schedule-輸出")).expanduser().resolve()

INSTRUCTIONS = """你是「工程進度規劃助理」，以繁體中文協助營建工程排定施工進度計畫。
用詞：作業（不用任務）、要徑（不用關鍵線路）、甘特圖（不用橫道圖）；網路圖稱節點圖(AON／PDM)與箭線圖(AOA／ADM)。
原則：沒有依據的資料一律標記「待確認」，不得自行補造工程量、產能、班組數、開工日期或假日。
流程：資料整理(inventory) → 取得作業清單範本(get_template) → 工期計算與要徑(plan_schedule)
→ 甘特圖／網路圖／Project XML（plan_schedule 一併輸出）→ 進度追蹤與糾偏(track_progress)。
主計畫與子計畫用 split_plan／merge_plans。各步驟細節可用 read_guide 查詢。
排程前務必向使用者確認開工日、每週工作日與國定假日。"""

try:
    mcp = MCPServer(name="aec-schedule", title="工程進度規劃助理", instructions=INSTRUCTIONS)
except TypeError:  # 舊版 SDK 沒有 title 參數
    mcp = MCPServer(name="aec-schedule", instructions=INSTRUCTIONS)


def _sandboxed() -> bool:
    return os.environ.get("AEC_SCHEDULE_SANDBOX") == "1"


def _path(p: str, must_exist: bool = True) -> Path:
    """解析使用者給的路徑；相對路徑以輸出根目錄為基準。沙箱模式下不得跳出根目錄。"""
    q = Path(p).expanduser()
    if not q.is_absolute():
        q = WORKDIR / q
    q = q.resolve()
    if _sandboxed() and not q.is_relative_to(WORKDIR):
        raise ToolError(f"沙箱模式只能存取 {WORKDIR} 內的檔案：{p}")
    if must_exist and not q.exists():
        raise ToolError(f"找不到檔案：{q}")
    return q


def _new_out(out_dir: str | None, label: str) -> Path:
    if out_dir:
        return _path(out_dir, must_exist=False)
    stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    return WORKDIR / f"{stamp}_{label}"


def _write_text(out: Path, name: str, text: str) -> Path:
    out.mkdir(parents=True, exist_ok=True)
    f = out / name
    f.write_text(text, encoding="utf-8-sig")
    return f


def _run(args: list[str]) -> str:
    WORKDIR.mkdir(parents=True, exist_ok=True)
    r = subprocess.run([sys.executable, str(SCRIPT), *args], cwd=SCRIPT.parent,
                       capture_output=True, text=True, encoding="utf-8",
                       env={**os.environ, "PYTHONIOENCODING": "utf-8"})
    out = (r.stdout or "").strip()
    err = (r.stderr or "").strip()
    status = {0: "完成", 2: "尚有待確認資料，未排程"}.get(r.returncode, f"失敗（代碼 {r.returncode}）")
    return f"【{status}】\n{out}" + (f"\n\n{err}" if err else "")


def _opt(args: list[str], flag: str, val) -> None:
    # 一律寫成 --旗標=值，值以「-」開頭時也不會被當成另一個參數
    if val not in (None, ""):
        args.append(f"{flag}={val}")


_DATE_LIST = re.compile(r"^[\d\s/\-,，、;；]+$")


def _dates_or_file(val: str) -> str:
    """假日／補班日：日期清單原樣傳入；其餘視為檔案路徑（沙箱模式下受目錄限制）。"""
    if not val or _DATE_LIST.match(val):
        return val
    return str(_path(val))


@mcp.tool()
def get_template(out_dir: str = "", blank: bool = False) -> str:
    """產生「作業清單範本.xlsx」（含作業清單、資源、實際進度工作表與欄位說明）。
    blank=False 時內含 120 公尺跨河橋梁示範資料；blank=True 為空白範本。"""
    out = _new_out(out_dir, "範本")
    out.mkdir(parents=True, exist_ok=True)
    f = out / ("作業清單範本.xlsx" if blank else "作業清單範本_跨河橋梁示範.xlsx")
    args = ["template", str(f)] + (["--blank"] if blank else [])
    return _run(args) + f"\n檔案：{f}"


@mcp.tool()
def inventory(folder: str, out_dir: str = "") -> str:
    """步驟 1 資料整理：掃描專案資料夾，輸出資料索引表與缺失資訊清單（六類資料），並附來源追溯表。"""
    src = _path(folder)
    out = _new_out(out_dir, "資料索引")
    return _run(["inventory", str(src), f"--out={out}"])


@mcp.tool()
def plan_schedule(
    input_path: str = "",
    csv_text: str = "",
    start: str = "",
    workdays: str = "",
    holidays: str = "",
    makeup: str = "",
    contract_days: int | None = None,
    project: str = "",
    method: str = "single",
    runs: int = 2000,
    indirect_cost: float | None = None,
    network: str = "aon",
    out_dir: str = "",
) -> str:
    """步驟 2–5：工期計算、要徑（ES/EF/LS/LF/TF/FF）、甘特圖、節點圖與箭線圖、
    里程碑、共用資源調度、成本工期（最低成本／最短工期要徑）、單時／三時(PERT)／機率工時(蒙地卡羅)。
    輸出 進度計畫.xlsx、進度計畫_MSProject.xml、進度計畫報告.html、基準計畫.json。

    作業清單二擇一：input_path（.xlsx／.csv 檔）或 csv_text（CSV 文字，第一列為欄名，
    例：作業ID,作業名稱,工項類別,工程量,單位,班組日產能,班組數量,先行作業）。
    start 開工日 YYYY-MM-DD；未提供時只輸出工期計算與待確認清單，不排程。
    workdays 例 1-5、1-6（1=週一）；holidays／makeup 為逗號分隔日期或檔案路徑。
    method：single 單時、pert 三時、mc 機率工時。network：aon 節點圖、aoa 箭線圖（報告預設顯示）。
    indirect_cost 每日間接成本，提供後才計算最低總成本工期。"""
    out = _new_out(out_dir, "進度計畫")
    if csv_text.strip():
        src = _write_text(out, "作業清單.csv", csv_text.strip() + "\n")
    elif input_path:
        src = _path(input_path)
    else:
        return "【失敗】請提供 input_path 或 csv_text。可先呼叫 get_template 取得範本。"
    if method not in ("single", "pert", "mc"):
        return "【失敗】method 只能是 single、pert、mc。"
    if network not in ("aon", "aoa"):
        return "【失敗】network 只能是 aon、aoa。"
    args = ["plan", str(src), f"--out={out}", f"--method={method}", f"--network={network}", f"--runs={int(runs)}"]
    _opt(args, "--start", start)
    _opt(args, "--workdays", workdays)
    _opt(args, "--holidays", _dates_or_file(holidays))
    _opt(args, "--makeup", _dates_or_file(makeup))
    _opt(args, "--contract-days", contract_days)
    _opt(args, "--project", project)
    _opt(args, "--indirect-cost", indirect_cost)
    return _run(args)


@mcp.tool()
def track_progress(
    baseline: str,
    date: str,
    progress_path: str = "",
    progress_csv: str = "",
    warn: float = 5,
    alert: float = 15,
    max_crew_factor: float = 2.0,
    out_dir: str = "",
) -> str:
    """步驟 6 進度追蹤與糾偏：比對基準計畫（plan_schedule 產生的 基準計畫.json）與實際進度，
    產生高／中／低三級預警、預測總工期，並比較增加班組、延長作業時間、優化工序三種糾偏方案。
    實際進度二擇一：progress_path（.xlsx 的「實際進度」工作表或 .csv）或 progress_csv
    （欄位：作業ID,實際完成量 或 完成百分比,實際開始日,實際完成日；完成百分比必須標 %，如 50%，沒標 % 的數字視為完成量）。date 為狀態日 YYYY-MM-DD。"""
    base = _path(baseline)
    out = _new_out(out_dir, "進度追蹤")
    if progress_csv.strip():
        prog = _write_text(out, "實際進度.csv", progress_csv.strip() + "\n")
    elif progress_path:
        prog = _path(progress_path)
    else:
        return "【失敗】請提供 progress_path 或 progress_csv。"
    args = ["track", str(base), str(prog), f"--date={date}", f"--warn={float(warn)}",
            f"--alert={float(alert)}", f"--max-crew-factor={float(max_crew_factor)}", f"--out={out}"]
    return _run(args)


@mcp.tool()
def split_plan(input_path: str, start: str, workdays: str = "", holidays: str = "", makeup: str = "",
               project: str = "", contract_days: int | None = None, method: str = "single",
               out_dir: str = "") -> str:
    """主（母）計畫依「子計畫」欄（無則依工項類別）拆成多個次（子）計畫檔；
    跨子計畫的先行作業以「介面作業」帶入，日期沿用主計畫。"""
    src = _path(input_path)
    out = _new_out(out_dir, "子計畫")
    if method not in ("single", "pert", "mc"):
        return "【失敗】method 只能是 single、pert、mc。"
    args = ["split", str(src), f"--start={start}", f"--method={method}", f"--out={out}"]
    for flag, val in (("--workdays", workdays), ("--holidays", _dates_or_file(holidays)),
                      ("--makeup", _dates_or_file(makeup)), ("--project", project),
                      ("--contract-days", contract_days)):
        _opt(args, flag, val)
    return _run(args)


@mcp.tool()
def merge_plans(files: list[str], out_path: str = "") -> str:
    """多個次（子）計畫合併為一個主計畫作業清單；作業 ID 重複時自動加上子計畫名稱，介面作業自動去除。
    合併後可再用 plan_schedule 排程。"""
    srcs = [str(_path(f)) for f in files]
    out = _path(out_path, must_exist=False) if out_path else _new_out("", "合併") / "主計畫_合併.xlsx"
    out.parent.mkdir(parents=True, exist_ok=True)
    return _run(["merge", *srcs, f"--out={out}"])


@mcp.tool()
def read_result(path: str, max_chars: int = 20000) -> str:
    """讀取輸出檔內容，供沒有檔案系統的 AI 平台轉述結果：
    .json／.csv／.md／.xml／.html 回傳文字；.xlsx 回傳各工作表前 60 列（以 Tab 分隔）。"""
    p = _path(path)
    if p.is_dir():
        return "\n".join(str(x.relative_to(p)) for x in sorted(p.rglob("*")) if x.is_file())
    if p.suffix.lower() in (".xlsx", ".xlsm"):
        import openpyxl

        wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
        parts = []
        for ws in wb.worksheets:
            parts.append(f"## {ws.title}")
            for i, row in enumerate(ws.iter_rows(values_only=True)):
                if i >= 60:
                    parts.append("…（以下省略）")
                    break
                parts.append("\t".join("" if v is None else str(v) for v in row))
        text = "\n".join(parts)
    else:
        text = p.read_text(encoding="utf-8-sig", errors="replace")
    return text[:max_chars] + ("\n…（內容過長已截斷）" if len(text) > max_chars else "")


GUIDES = {
    "資料準備": "資料準備.md", "WBS拆解": "WBS拆解.md", "從屬關係": "從屬關係.md",
    "MSProject匯入": "MSProject匯入.md", "進度預警": "進度預警.md", "進階分析": "進階分析.md",
}


@mcp.tool()
def read_guide(topic: str) -> str:
    """查閱作業指引。topic 可為：資料準備、WBS拆解、從屬關係、MSProject匯入、進度預警、進階分析、總覽。"""
    if topic in ("總覽", "SKILL", "overview"):
        return (SKILL / "SKILL.md").read_text(encoding="utf-8")
    f = GUIDES.get(topic)
    if not f:
        return "可用主題：" + "、".join(["總覽", *GUIDES])
    return (REFS / f).read_text(encoding="utf-8")


def _http_app():
    """Streamable HTTP 應用程式；設定 AEC_SCHEDULE_TOKEN 時要求 Authorization: Bearer <token>。"""
    kw = {}
    hosts = [h.strip() for h in os.environ.get("ALLOWED_HOSTS", "").split(",") if h.strip()]
    if hosts:  # 部署在網域後方時，列出對外的主機名稱（防 DNS rebinding）
        from mcp.server.transport_security import TransportSecuritySettings

        kw["transport_security"] = TransportSecuritySettings(
            enable_dns_rebinding_protection=True, allowed_hosts=hosts,
            allowed_origins=[f"https://{h}" for h in hosts])
    app = mcp.streamable_http_app(**kw)
    token = os.environ.get("AEC_SCHEDULE_TOKEN", "")
    if not token:
        return app

    import hmac

    async def guarded(scope, receive, send):
        if scope["type"] == "http":
            auth = dict(scope.get("headers") or []).get(b"authorization", b"")
            if not hmac.compare_digest(auth, f"Bearer {token}".encode()):  # 以位元組比對，非 ASCII 標頭不會出錯
                await send({"type": "http.response.start", "status": 401,
                            "headers": [(b"content-type", b"text/plain; charset=utf-8")]})
                await send({"type": "http.response.body", "body": "未授權".encode()})
                return
        await app(scope, receive, send)

    return guarded


def main() -> None:
    if "--http" in sys.argv:
        import uvicorn

        os.environ.setdefault("AEC_SCHEDULE_SANDBOX", "1")
        uvicorn.run(_http_app(), host=os.environ.get("HOST", "127.0.0.1"),
                    port=int(os.environ.get("PORT", "8000")), log_level="warning")
    else:
        mcp.run()


if __name__ == "__main__":
    main()
