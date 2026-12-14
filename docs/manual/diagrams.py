"""手冊用解說圖（SVG）。字型使用系統中文字型，嵌入為 <img> 時不依賴網路字型。"""

FONT = "'Noto Sans CJK TC','Noto Sans TC','Microsoft JhengHei','PingFang TC',sans-serif"
INK, MUTE, LINE, PAPER = "#1c2430", "#5b6472", "#c9c2b4", "#fbfaf7"
BLUE, RED, ORANGE = "#1f4fd1", "#d9431e", "#e8892b"


def _svg(w, h, body):
    return (f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {w} {h}" width="{w}" height="{h}" '
            f'font-family="{FONT}"><rect width="{w}" height="{h}" fill="{PAPER}"/>'
            f'<defs><marker id="ar" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto">'
            f'<path d="M0 0L10 5L0 10z" fill="{MUTE}"/></marker></defs>{body}</svg>')


def box(x, y, w, h, title, sub="", fill="#fff", stroke=LINE, color=INK, size=17):
    s = f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="8" fill="{fill}" stroke="{stroke}" stroke-width="1.5"/>'
    ty = y + h / 2 + (-6 if sub else 6)
    s += f'<text x="{x + w / 2}" y="{ty}" text-anchor="middle" font-size="{size}" font-weight="700" fill="{color}">{title}</text>'
    if sub:
        s += f'<text x="{x + w / 2}" y="{ty + 22}" text-anchor="middle" font-size="13" fill="{MUTE}">{sub}</text>'
    return s


def arrow(x1, y1, x2, y2, dash=False):
    d = ' stroke-dasharray="5 4"' if dash else ""
    return f'<line x1="{x1}" y1="{y1}" x2="{x2}" y2="{y2}" stroke="{MUTE}" stroke-width="1.6"{d} marker-end="url(#ar)"/>'


def label(x, y, t, size=13, color=MUTE, weight=400, anchor="middle"):
    return f'<text x="{x}" y="{y}" text-anchor="{anchor}" font-size="{size}" font-weight="{weight}" fill="{color}">{t}</text>'


def architecture():
    b = label(40, 40, "系統架構：一套規則、一個排程引擎、多種使用介面", 18, INK, 700, "start")
    # 核心
    b += box(330, 70, 340, 64, "核心規則", "用詞固定・不補造資料・六步流程", "#eef2fd", BLUE, BLUE)
    b += box(330, 160, 340, 64, "排程引擎 schedule.py", "Python＋openpyxl：要徑、追蹤、進階分析", "#fff4ee", RED, RED)
    b += arrow(500, 134, 500, 158)
    # 介面
    cols = [("Claude 技能包", "Claude 網頁／App／Code"), ("MCP 伺服器", "Desktop・Cursor・VS Code\nGemini CLI・Codex・ChatGPT"),
            ("ChatGPT 自訂 GPT", "Code Interpreter 執行"), ("Gemini／Copilot", "Gem・M365 代理程式\n整理作業清單 CSV"),
            ("線上進度模擬器", "瀏覽器・GitHub Pages")]
    xs = [20, 220, 420, 620, 820]
    for (t, s), x in zip(cols, xs):
        lines = s.split("\n")
        b += f'<rect x="{x}" y="290" width="180" height="84" rx="8" fill="#fff" stroke="{LINE}" stroke-width="1.5"/>'
        b += label(x + 90, 318, t, 15, INK, 700)
        for i, ln in enumerate(lines):
            b += label(x + 90, 342 + i * 18, ln, 12)
    for x in xs[:3]:
        b += arrow(500, 224, x + 90, 288)
    b += arrow(500, 224, xs[4] + 90, 288, dash=True)
    b += f'<path d="M{xs[3] + 90} 376 C {xs[3] + 90} 404, {xs[4] + 90} 404, {xs[4] + 90} 378" stroke="{ORANGE}" stroke-width="1.6" stroke-dasharray="5 4" fill="none" marker-end="url(#ar)"/>'
    b += label(xs[3] + 190, 416, "貼上 CSV 計算", 12, "#b35d10", 700)
    # 輸出
    outs = ["Excel 進度計畫", "Project XML", "HTML 報告", "基準計畫 JSON", "預警報告"]
    for i, o in enumerate(outs):
        x = 20 + i * 120
        b += f'<rect x="{x}" y="470" width="112" height="36" rx="18" fill="#f3efe7" stroke="{LINE}"/>'
        b += label(x + 56, 493, o, 12, INK, 500)
    b += f'<path d="M{xs[0] + 90} 376 L{xs[0] + 90} 400 L{xs[2] + 90} 400 L{xs[2] + 90} 376 M{xs[1] + 90} 400 L{xs[1] + 90} 400" fill="none" stroke="{MUTE}" stroke-width="1.6"/>'
    b += arrow(xs[1] + 90, 400, xs[1] + 90, 466)
    b += label(xs[1] + 100, 438, "產出檔", 12, MUTE, 700, "start")
    b += label(640, 486, "實線：直接呼叫排程引擎", 12, MUTE, 400, "start")
    b += label(640, 506, "虛線：模擬器內建同一套計算（JavaScript 版）", 12, MUTE, 400, "start")
    return _svg(1020, 530, b)


def workflow():
    steps = [("1", "施工資料整理", "資料索引表\n缺失資訊清單"), ("2", "WBS 作業拆解", "作業ID\n工項類別"),
             ("3", "工期計算", "工程量 ÷\n(產能 × 班組)"), ("4", "從屬關係與要徑", "FS/SS/FF/SF\nES・EF・LS・LF・TF"),
             ("5", "甘特圖與網路圖", "Excel・XML\nHTML 報告"), ("6", "追蹤與糾偏", "預警分級\n三種方案")]
    b = label(30, 38, "六步作業流程：前一步沒完成，不進下一步", 18, INK, 700, "start")
    for i, (n, t, s) in enumerate(steps):
        x = 20 + i * 168
        hot = n in ("4", "6")
        b += f'<rect x="{x}" y="62" width="148" height="150" rx="10" fill="#fff" stroke="{RED if hot else LINE}" stroke-width="{2 if hot else 1.5}"/>'
        b += f'<circle cx="{x + 30}" cy="94" r="17" fill="{RED if hot else INK}"/>'
        b += label(x + 30, 100, n, 17, "#fff", 700)
        b += label(x + 74, 140, t, 15, INK, 700)
        for j, ln in enumerate(s.split("\n")):
            b += label(x + 74, 166 + j * 19, ln, 12)
        if i < 5:
            b += arrow(x + 150, 137, x + 166, 137)
    b += f'<path d="M{20 + 5 * 168 + 74} 214 C {20 + 5 * 168 + 74} 262, {20 + 3 * 168 + 74} 262, {20 + 3 * 168 + 74} 216" fill="none" stroke="{ORANGE}" stroke-width="1.6" stroke-dasharray="5 4" marker-end="url(#ar)"/>'
    b += label(20 + 4 * 168 + 74, 278, "落後時回到邏輯與資源調整", 12, "#b35d10")
    b += label(20 + 1 * 168 + 74, 250, "缺資料 → 標「待確認」並詢問，不自行補值", 12, RED, 700)
    return _svg(1030, 292, b)


def dataflow():
    b = label(30, 36, "資料流：一份作業清單，從排程到追蹤", 18, INK, 700, "start")
    b += box(30, 70, 200, 70, "作業清單.xlsx", "作業清單・資源 工作表")
    b += box(300, 70, 160, 70, "plan", "排程與進階分析", "#fff4ee", RED, RED)
    outs = [("進度計畫.xlsx", 60), ("進度計畫_MSProject.xml", 112), ("進度計畫報告.html", 164), ("基準計畫.json", 216)]
    for t, y in outs:
        hot = "json" in t
        b += f'<rect x="530" y="{y - 22}" width="210" height="38" rx="19" fill="{"#eef2fd" if hot else "#f3efe7"}" stroke="{BLUE if hot else LINE}"/>'
        b += label(635, y + 2, t, 13, BLUE if hot else INK, 700 if hot else 500)
        b += arrow(462, 105, 528, y - 3)
    b += arrow(232, 105, 298, 105)
    b += box(30, 250, 200, 70, "實際進度", "「實際進度」工作表")
    b += box(300, 250, 160, 70, "track", "偏差・預警・糾偏", "#fff4ee", RED, RED)
    b += arrow(232, 285, 298, 285)
    b += f'<path d="M635 236 L635 262 L462 285" fill="none" stroke="{BLUE}" stroke-width="1.6" marker-end="url(#ar)"/>'
    b += label(560, 266, "比較基準", 12, BLUE, 700)
    for t, y in (("進度偏差分析.xlsx", 290), ("進度預警報告.html", 340)):
        b += f'<rect x="530" y="{y - 22}" width="210" height="38" rx="19" fill="#f3efe7" stroke="{LINE}"/>'
        b += label(635, y + 2, t, 13, INK, 500)
        b += arrow(462, 290, 528, y - 3)
    b += label(860, 112, "Project「開啟」XML", 12, MUTE, 400)
    b += arrow(742, 108, 790, 108)
    return _svg(960, 370, b)


def deploy_choice():
    b = label(30, 36, "該用哪個平台？", 18, INK, 700, "start")
    b += box(330, 60, 300, 56, "使用者已在用哪個 AI 助理？", "", "#fff", INK, INK, 15)
    opts = [("Claude", "技能包", "完整功能"), ("支援 MCP 的工具", "MCP 伺服器", "完整功能"),
            ("ChatGPT", "自訂 GPT", "完整功能"), ("Gemini／M365 Copilot", "Gem／代理程式", "整理＋模擬器計算"),
            ("沒有 AI 助理", "線上模擬器", "瀏覽器即用")]
    for i, (q, a, c) in enumerate(opts):
        x = 20 + i * 188
        b += arrow(480, 118, x + 85, 168)
        b += label(x + 85, 186, q, 13, MUTE, 700)
        full = c == "完整功能"
        b += f'<rect x="{x}" y="198" width="170" height="70" rx="8" fill="{"#eef2fd" if full else "#fff"}" stroke="{BLUE if full else LINE}" stroke-width="1.5"/>'
        b += label(x + 85, 228, a, 14, BLUE if full else INK, 700)
        b += label(x + 85, 252, c, 12, RED if not full else MUTE, 700 if not full else 400)
    return _svg(960, 290, b)


ALL = {"架構圖": architecture, "流程圖": workflow, "資料流": dataflow, "平台選擇": deploy_choice}


def design_process():
    b = label(30, 36, "設計方法：需求 → 決策 → 實作 → 驗證，依回饋反覆迭代", 18, INK, 700, "start")
    st = [("需求分析", "10 張圖卡\n拆出功能與規則"), ("設計決策", "架構、演算法\n用詞、資料原則"),
          ("實作", "排程引擎\n技能指令・模擬器"), ("驗證", "人工核算\n瀏覽器・用戶端測試"),
          ("交付", "技能包・報告\nGitHub・網站")]
    for i, (t, s) in enumerate(st):
        x = 20 + i * 196
        hot = t == "驗證"
        b += f'<rect x="{x}" y="64" width="170" height="104" rx="10" fill="{"#fff4ee" if hot else "#fff"}" stroke="{RED if hot else LINE}" stroke-width="1.6"/>'
        b += label(x + 85, 98, t, 16, RED if hot else INK, 700)
        for j, ln in enumerate(s.split("\n")):
            b += label(x + 85, 124 + j * 19, ln, 12.5)
        if i < 4:
            b += arrow(x + 172, 116, x + 194, 116)
    b += f'<path d="M{20 + 3 * 196 + 85} 170 C {20 + 3 * 196 + 85} 226, {20 + 1 * 196 + 85} 226, {20 + 1 * 196 + 85} 172" fill="none" stroke="{ORANGE}" stroke-width="1.6" stroke-dasharray="5 4" marker-end="url(#ar)"/>'
    b += label(20 + 2 * 196 + 85, 196, "發現錯誤或使用者回饋 → 修正設計", 12.5, "#b35d10", 700)
    b += f'<path d="M{20 + 4 * 196 + 85} 170 C {20 + 4 * 196 + 85} 262, {20 + 85} 262, {20 + 85} 172" fill="none" stroke="{BLUE}" stroke-width="1.4" stroke-dasharray="2 4" marker-end="url(#ar)"/>'
    b += label(20 + 2 * 196 + 85, 276, "新需求（範例、用詞、進階功能、多平台、手冊）→ 下一輪迭代", 12.5, BLUE, 700)
    return _svg(1000, 296, b)


def modules():
    b = label(30, 36, "排程引擎模組相依（箭頭：呼叫方向）", 18, INK, 700, "start")
    b += box(390, 60, 220, 58, "schedule.py", "命令列入口・六個子指令", "#fff4ee", RED, RED, 16)
    mids = [("core.py", "資料讀取・日曆・CPM"), ("analysis.py", "里程碑・資源・成本・機率"),
            ("aoa.py", "箭線圖轉換"), ("subplans.py", "拆分・合併"), ("tracking.py", "追蹤・預警・糾偏")]
    xs = [20, 215, 410, 605, 800]
    for (t, sub), x in zip(mids, xs):
        b += box(x, 170, 180, 58, t, sub, "#fff", LINE, INK, 15)
        b += arrow(500, 120, x + 90, 168)
    b += f'<line x1="{xs[0] + 90}" y1="246" x2="{xs[4] + 90}" y2="246" stroke="{LINE}" stroke-width="1.4"/>'
    for x in xs:
        b += f'<line x1="{x + 90}" y1="230" x2="{x + 90}" y2="246" stroke="{LINE}" stroke-width="1.4"/>'
    b += label(500, 264, "皆以 core.py 的 Task／Link／WorkCalendar 為共同資料結構", 12, MUTE, 400)
    b += box(20, 296, 170, 58, "openpyxl", "唯一外部套件", "#f3efe7", LINE, MUTE, 14)
    b += box(250, 296, 200, 58, "exporters.py", "Excel・XML・HTML", "#fff", LINE, INK, 15)
    b += box(510, 296, 210, 58, "exporters_adv.py", "進階分析的表與圖", "#fff", LINE, INK, 15)
    b += f'<path d="M390 89 L205 89 L205 280 L300 280 L300 294" fill="none" stroke="{MUTE}" stroke-width="1.6" stroke-dasharray="5 4" marker-end="url(#ar)"/>'
    b += label(212, 150, "輸出", 12, MUTE, 700, "start")
    b += arrow(452, 325, 508, 325)
    b += box(780, 296, 200, 58, "MCP 伺服器", "以子行程呼叫 schedule.py", "#eef2fd", BLUE, BLUE, 14)
    return _svg(1000, 376, b)


ALL.update({"設計方法": design_process, "模組": modules})
