#!/usr/bin/env python3
"""工程進度規劃助理 — 命令列工具

子命令：
  template   產生輸入範本（作業清單＋實際進度＋填寫說明，附跨河橋梁示範資料）
  inventory  掃描專案資料夾，產出資料索引表與缺失資訊清單
  plan       工期計算 → 邏輯檢查 → CPM 要徑 → Excel／Project XML／HTML 報告
  split      主計畫拆成次計畫（含介面作業）
  merge      多個次計畫合併為主計畫
  track      以基準計畫比對實際進度：偏差分析、預警分級、糾偏方案、預測甘特圖

範例：
  python3 schedule.py template 範本.xlsx
  python3 schedule.py inventory ./專案資料 --out ./輸出
  python3 schedule.py plan 範本.xlsx --start 2027-01-04 --workdays 1-6 --holidays 假日.txt --project 某跨河橋梁新建工程 --out ./輸出
  python3 schedule.py track ./輸出/基準計畫.json 範本.xlsx --date 2027-01-13 --out ./輸出
"""
from __future__ import annotations

import argparse
import datetime as dt
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from core import (PENDING, ScheduleError, WorkCalendar, compute_durations, cpm,  # noqa: E402
                  critical_chains, load_tasks, logic_checks, parse_date, parse_dates,
                  parse_workdays, topo_order)

WEEK = "一二三四五六日"


def workdays_label(wd: set[int]) -> str:
    return "每週工作日：週" + "、".join(WEEK[d - 1] for d in sorted(wd))


# ================================================================ template

# 示範案例：跨河橋梁 120 m（3 跨 × 40 m 預力混凝土 I 型梁，2 橋台＋2 河中橋墩，橋寬 13 m）
# 成本單位：萬元；三時估計單位：工作日。所有數值為操作練習用的假設值。
_D = ["作業ID", "子計畫", "WBS編碼", "工項類別", "作業名稱", "作業描述", "單位", "工程量", "班組日產能", "班組數量",
      "工期", "先行作業", "目標日期", "資源", "直接成本", "趕工工期", "趕工成本", "樂觀工期", "最可能工期",
      "悲觀工期", "作業要求", "資料來源"]
_DEMO_ROWS = [
    ["A", "下部工程", "1.1", "施工準備", "施工準備及測量放樣", "控制點檢測、橋軸線與墩台放樣、工區佈置", "", "", "", "", 10, "",
     "", "", 120, 8, 160, "", "", "", "放樣成果經監造複測", "施工計畫書 §2.1"],
    ["B", "下部工程", "1.2", "施工準備", "施工便道及河中圍堰", "施工便橋、鋼板樁圍堰與河道導流（枯水期）", "", "", "", "", 15, "A",
     "", "履帶吊車×1", 900, 12, 990, 12, 15, 22, "圍堰水密、導流斷面符合水利審查", "施工計畫書 §2.3；河川公地使用許可"],
    ["C", "下部工程", "2.1", "下部結構", "基樁施工", "全套管基樁 Φ1.5 m，橋台 2×8 支、橋墩 2×10 支", "支", 36, 1, 2, "", "B",
     "", "全套管機×2, 履帶吊車×1", 2600, 14, 2780, 15, 18, 27, "樁長、垂直度、完整性試驗合格", "工程數量表 第3項；基樁班組產能統計"],
    ["D", "下部工程", "2.2", "下部結構", "樁帽施工", "開挖、樁頭打除、鋼筋模板、混凝土澆置", "座", 4, 0.25, 1, "", "C SS+6, C FF+4",
     "", "混凝土泵送車×1", 600, 13, 645, "", "", "", "混凝土強度、尺寸符合設計", "工程數量表 第5項；施工計畫書 §3.2 搭接"],
    ["E", "下部工程", "2.3", "下部結構", "橋墩及橋台身施工", "墩柱、帽梁、橋台牆身與支承墊", "座", 4, 0.2, 1, "", "D SS+8, D FF+5",
     "", "混凝土泵送車×1, 履帶吊車×1", 1500, 16, 1640, 17, 20, 26, "墩柱垂直度、支承墊高程", "工程數量表 第6項；施工計畫書 §3.3"],
    ["N", "下部工程", "2.9", "下部結構", "下部結構完成里程碑", "墩台完成、交付架梁", "", "", "", "", 0, "E",
     "2027-03-15", "", "", "", "", "", "", "", "墩台檢驗合格", "施工計畫書 §1.4 分段里程碑"],
    ["F", "上部工程", "3.1", "上部結構", "預力I型梁預鑄", "預鑄場製作 3 跨 × 5 支 = 15 支、養護與預力施拉", "支", 15, 0.5, 1, "", "A",
     "", "預鑄門型吊車×1", 2400, 26, 2448, "", "", "", "預力施拉紀錄、梁體外觀", "工程數量表 第8項；預鑄場產能統計；預鑄場設置及梁模進場 2027-01-21（材料進場計畫，梁模晚 5 天到場）"],
    ["G", "上部工程", "3.2", "上部結構", "預力梁吊裝", "雙吊車抬吊架設", "支", 15, 3, 1, "", "N, F FS+7",
     "", "履帶吊車×2", 450, 4, 510, 4, 5, 9, "吊裝計畫審查、支承座定位", "吊裝計畫書；吊裝班組產能統計"],
    ["H", "上部工程", "3.3", "上部結構", "橋面板及橫隔梁", "120 m × 13 m 場鑄橋面板", "m²", 1560, 60, 2, "", "G",
     "", "混凝土泵送車×1", 1800, 10, 1875, 11, 13, 18, "橋面高程、平整度", "工程數量表 第10項；施工計畫書 §4.2"],
    ["I", "附屬及驗收", "4.1", "附屬工程", "引道填築及擋土牆", "兩端引道填土與加勁擋土牆", "", "", "", "", 20, "E",
     "", "履帶吊車×1", 1200, 16, 1240, 17, 20, 26, "壓實度試驗合格", "施工計畫書 §5.1"],
    ["J", "附屬及驗收", "4.2", "附屬工程", "伸縮縫、護欄及排水", "兩側護欄 2 × 120 m，含伸縮縫與排水孔", "m", 240, 20, 1, "", "H FS+7",
     "", "", 600, 9, 624, 10, 12, 15, "護欄線形、伸縮縫間隙", "工程數量表 第12項；橋面板養護 7 天（施工規範）"],
    ["K", "附屬及驗收", "4.3", "附屬工程", "橋面瀝青鋪裝", "AC 鋪面 5 cm", "m²", 1560, 800, 1, "", "J, I",
     "", "", 300, "", "", "", "", "", "厚度、平整度、壓實度", "工程數量表 第14項"],
    ["L", "附屬及驗收", "5.1", "驗收移交", "載重試驗及竣工驗收", "靜載試驗、竣工查驗", "", "", "", "", 5, "K",
     "", "", 150, 4, 170, "", "", "", "試驗報告與竣工資料齊全", "契約 第18條 驗收規定"],
    ["M", "附屬及驗收", "5.2", "驗收移交", "通車移交里程碑", "通車、移交管理機關", "", "", "", "", 0, "L",
     "2027-05-11", "", "", "", "", "", "", "", "移交清冊完成", "契約 第7條 工期節點（110 工作日）"],
]
# 最早開始日（選填）：F 須待預鑄場設置及梁模進場；梁模晚 5 天到場，F 由第 11 天延到第 16 天開工
_DEMO_SNET = {"F": "2027-01-21"}
DEMO = [dict(zip(_D, r), **({"最早開始日": _DEMO_SNET[r[0]]} if r[0] in _DEMO_SNET else {})) for r in _DEMO_ROWS]
DEMO_CAPS = [["履帶吊車", 2, "80 噸級，河岸側作業"], ["全套管機", 2, "Φ1.5 m"], ["混凝土泵送車", 2, ""],
             ["預鑄門型吊車", 1, "預鑄場"]]
# 狀態日 2027-02-18（每週工作 6 天）的回報：基樁進度落後；預鑄梁因梁模晚到、鋼腱延遲而落後
PROGRESS_DEMO = [
    ["A", "", "100%", "2027-01-04", "2027-01-14", ""],
    ["B", "", "100%", "2027-01-15", "2027-02-01", ""],
    ["C", 18, "", "2027-02-02", "", "卵礫石層鑽掘緩慢，套管機故障停機 3 天"],
    ["D", 2, "", "2027-02-09", "", ""],
    ["F", 11, "", "2027-01-21", "", "梁模晚 5 天進場；鋼腱到貨延遲"],
]


def cmd_template(a):
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill

    wb = openpyxl.Workbook()
    head = PatternFill("solid", fgColor="FBEDE7")
    ws = wb.active
    ws.title = "作業清單"
    from subplans import HEADERS as hdr
    ws.append(hdr)
    for r in ([] if a.blank else DEMO):
        ws.append([r.get(h, "") for h in hdr])
    for c in ws[1]:
        c.font, c.fill = Font(bold=True), head
        c.alignment = Alignment(horizontal="center")
    from openpyxl.utils import get_column_letter
    for i, h in enumerate(hdr, 1):
        ws.column_dimensions[get_column_letter(i)].width = {"作業名稱": 18, "作業描述": 24, "先行作業": 14, "資源": 22,
                                                            "作業要求": 22, "資料來源": 30, "備註": 18}.get(h, 9)
    ws.freeze_panes = "B2"

    ws = wb.create_sheet("資源")
    ws.append(["資源名稱", "可用數量", "備註"])
    for r in ([] if a.blank else DEMO_CAPS):
        ws.append(r)
    for c in ws[1]:
        c.font, c.fill = Font(bold=True), head
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["C"].width = 24

    ws = wb.create_sheet("實際進度")
    ws.append(["作業ID", "實際完成量", "完成百分比", "實際開始日", "實際完成日", "備註"])
    for r in ([] if a.blank else PROGRESS_DEMO):
        ws.append(r)
    for c in ws[1]:
        c.font, c.fill = Font(bold=True), head
    # 完成百分比欄預設為百分比格式：在 Excel 輸入 50 會自動變成 50%
    for r in range(2, 301):
        if not isinstance(ws.cell(r, 3).value, str):
            ws.cell(r, 3).number_format = "0%"
    for col, w in zip("ABCDEF", [8, 11, 11, 12, 12, 24]):
        ws.column_dimensions[col].width = w

    ws = wb.create_sheet("填寫說明")
    notes = [
        ("欄位", "說明"),
        ("作業ID", "唯一代碼，可用 A、B… 或 01、02…；不可重複"),
        ("WBS編碼／工項類別", "依專業或區域拆解，例 2.1／安裝施工；工項類別會成為 Project 的摘要作業"),
        ("工程量／單位", "取自工程量清單；沒有依據請填「待確認」，不要估"),
        ("班組日產能", "單一班組每工作日完成量（與工程量同單位），依歷史資料或施工方案"),
        ("班組數量", "同時投入的班組數"),
        ("工期", "可直接填工作日數；留空時自動計算：工程量 ÷（班組日產能 × 班組數量），無條件進位。里程碑填 0"),
        ("先行作業", "多個以逗號分隔；預設 FS。可寫 B SS+2、C FF-1、D SF（FS 完成-開始／SS 開始-開始／FF 完成-完成／SF 開始-完成）"),
        ("資料來源", "每個數字的出處（檔名＋頁次/條次），供來源追溯表使用"),
        ("子計畫", "選填。主計畫可依此欄拆成次計畫（split），或由多個次計畫合併（merge）"),
        ("最早開始日", "選填。不得早於此日開工（材料進場、許可取得、介面作業）"),
        ("目標日期", "選填。里程碑或契約節點日，計算里程碑要徑與餘裕"),
        ("資源", "選填。共用機具／設備，例「履帶吊車×2, 全套管機×1」；可用數量填在「資源」工作表"),
        ("直接成本／趕工工期／趕工成本", "選填。用於成本工期分析：成本斜率 =（趕工成本 − 直接成本）÷（工期 − 趕工工期）"),
        ("樂觀／最可能／悲觀工期", "選填。三時估計（PERT）與蒙地卡羅機率分析用，需 樂觀 ≤ 最可能 ≤ 悲觀"),
        ("實際進度表", "填「實際完成量」或「完成百分比」擇一；已完工請填實際完成日"),
        ("完成百分比", "必須標 %，例如 50%（或用 Excel 百分比格式）；沒標 % 的數字視為完成量，不當百分比"),
    ]
    for r in notes:
        ws.append(r)
    ws["A1"].font = ws["B1"].font = Font(bold=True)
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 100
    wb.save(a.out)
    print(f"已產生範本：{a.out}")


# ================================================================ inventory

CATEGORIES = {
    "工程量清單": ["工程量", "數量", "清單", "boq", "標單", "價目", "詳細表", "預算"],
    "施工組織設計": ["施工組織", "施工計畫書", "施工計畫", "施工計劃", "施工方案", "施工規劃", "作業計畫"],
    "設計圖說": ["圖", "dwg", "dxf", "平面", "系統", "昇位", "配置", "rvt", "ifc"],
    "材料進場計畫": ["材料", "進場", "採購", "到貨", "訂料"],
    "班組產能統計": ["產能", "班組", "工率", "工班", "人力", "功效"],
    "合約工期節點": ["合約", "合同", "契約", "工期", "里程碑", "節點", "期程"],
}
HINT = {
    "工程量清單": "缺少工程量，無法計算工期",
    "施工組織設計": "缺少施工順序與搭接依據，從屬關係需人工確認",
    "設計圖說": "無法核對工程量與作業面",
    "材料進場計畫": "無法判斷材料供應對開工時間的限制",
    "班組產能統計": "缺少產能依據，工期計算需「待確認」",
    "合約工期節點": "缺少開工日與完工節點，無法比對合約工期",
}


def cmd_inventory(a):
    import openpyxl
    from openpyxl.styles import Font, PatternFill

    root = Path(a.folder)
    files = [p for p in sorted(root.rglob("*")) if p.is_file() and not p.name.startswith((".", "~$"))]
    rows, found = [], {k: [] for k in CATEGORIES}
    for i, p in enumerate(files, 1):
        name = p.name.lower()
        cats = [k for k, kws in CATEGORIES.items() if any(kw in name for kw in kws)]
        for c in cats:
            found[c].append(p.name)
        rows.append([f"D{i:03d}", str(p.relative_to(root)), p.suffix.lstrip(".").upper(),
                     f"{p.stat().st_size / 1024:.0f} KB", "、".join(cats) or "未分類（請人工判讀）", "待讀取"])
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "資料索引表"
    ws.append(["文件編號", "檔案路徑", "格式", "大小", "初步分類（依檔名）", "解析狀態"])
    for r in rows:
        ws.append(r)
    ws2 = wb.create_sheet("缺失資訊清單")
    ws2.append(["資料類別", "狀態", "對應檔案", "影響"])
    for k in CATEGORIES:
        ws2.append([k, "已提供" if found[k] else "缺漏", "、".join(found[k]) or "—",
                    "—" if found[k] else HINT[k]])
    for w in (ws, ws2):
        for c in w[1]:
            c.font, c.fill = Font(bold=True), PatternFill("solid", fgColor="FBEDE7")
        for col in "ABCDEF":
            w.column_dimensions[col].width = 22
    ws.column_dimensions["B"].width = 50
    wb.save(out / "資料索引表.xlsx")
    print(f"共 {len(files)} 個檔案。資料索引表：{out / '資料索引表.xlsx'}")
    for k in CATEGORIES:
        print(f"  {'✔' if found[k] else '✘'} {k}：{'、'.join(found[k]) or '缺漏 — ' + HINT[k]}")


# ================================================================ plan

def build_calendar(a) -> tuple[WorkCalendar, list[dict]]:
    issues = []
    wd = parse_workdays(a.workdays or "1-5")
    if not a.workdays:
        issues.append({"作業ID": "—", "作業名稱": "工作日曆", "欄位": "工作日",
                       "問題": "未指定每週工作日，暫採週一至週五，待確認", "等級": PENDING})
    hol = parse_dates(a.holidays)
    if not a.holidays:
        issues.append({"作業ID": "—", "作業名稱": "工作日曆", "欄位": "假日",
                       "問題": "未提供國定假日／停工日清單，日曆未排除任何假日，待確認", "等級": PENDING})
    cal = WorkCalendar(parse_date(a.start), wd, hol, parse_dates(getattr(a, "makeup", None)))
    return cal, issues


METHOD_ZH = {"single": "單時估計", "pert": "三時估計（PERT）", "mc": "機率工時（蒙地卡羅＋PERT）"}


def prepare(a):
    """讀檔 → 工期 → 邏輯檢查 → 日曆 → CPM。回傳 (tasks, cal, total, issues, meta, caps)；資料不足時 cal 為 None。"""
    from core import load_capacities, snet_index

    tasks = load_tasks(a.input)
    caps = load_capacities(a.input)
    method = getattr(a, "method", "single") or "single"
    issues = compute_durations(tasks, method)
    topo_order(tasks)  # 先檢查閉環
    issues += logic_checks(tasks)
    if not a.start:
        issues.insert(0, {"作業ID": "—", "作業名稱": "開工日期", "欄位": "開工日",
                          "問題": "未提供開工日期，無法換算日曆日期（不自行假設）", "等級": PENDING})
    meta = {"project": a.project or Path(a.input).stem, "method": method, "method_zh": METHOD_ZH[method]}
    if any(t.duration is None for t in tasks) or not a.start:
        return tasks, None, 0, issues, meta, caps
    cal, cal_issues = build_calendar(a)
    issues = cal_issues + issues
    meta["workdays_label"] = workdays_label(cal.workdays)
    for t in tasks:
        if t.snet:
            t.min_es = snet_index(cal, t.snet)
    total = cpm(tasks)
    return tasks, cal, total, issues, meta, caps


def advanced(tasks, cal, total, issues, meta, caps, a):
    """AOA、里程碑、資源、成本工期、工期估計。各項失敗不影響主排程。"""
    from analysis import crash, milestones, montecarlo, pert, resources
    from aoa import AOA

    adv = {}
    try:
        adv["aoa"] = AOA(tasks)
    except Exception as e:  # pragma: no cover
        issues.append({"作業ID": "—", "作業名稱": "AOA", "欄位": "箭線圖", "問題": f"無法轉換：{e}", "等級": "複核"})
    adv["milestones"] = milestones(tasks, cal)
    for m in adv["milestones"]:
        if m["餘裕"] is not None and m["餘裕"] < 0:
            issues.insert(0, {"作業ID": m["作業ID"], "作業名稱": m["里程碑"], "欄位": "目標日期",
                              "問題": f"預計 {m['預計日期']} 達成，晚於目標 {m['目標日期']}（{m['狀態']}）", "等級": "複核"})
    if any(t.resources for t in tasks):
        adv["res"] = resources(tasks, total, caps)
        issues += adv["res"].get("issues", [])
    if any(t.slope is not None for t in tasks):
        ind = getattr(a, "indirect_cost", None)
        base = tasks
        if meta["method"] != "single":
            # 成本資料對應的是「正常工期」（單時估計），趕工分析一律以單時工期計算
            import copy

            base = copy.deepcopy(tasks)
            compute_durations(base, "single")
            cpm(base)
        adv["cost"] = crash(base, ind)
        adv["cost"]["basis_single"] = meta["method"] != "single"
        adv["cost"]["tasks"] = base
        adv["cost"]["indirect"] = ind
        if ind is None:
            issues.append({"作業ID": "—", "作業名稱": "成本工期", "欄位": "間接成本",
                           "問題": "未提供每日間接成本（--indirect-cost），只能算最短工期，無法求最低成本工期", "等級": PENDING})
    has3 = any(t.te is not None for t in tasks)
    target = a.contract_days
    if meta["method"] in ("pert", "mc") and has3:
        adv["pert"] = pert(tasks, target)
        if meta["method"] == "mc":
            adv["mc"] = montecarlo(tasks, target, runs=a.runs)
    elif meta["method"] in ("pert", "mc"):
        issues.append({"作業ID": "—", "作業名稱": "工期估計", "欄位": "三時估計",
                       "問題": "選擇三時／機率估計，但沒有作業填寫樂觀／最可能／悲觀工期", "等級": PENDING})
    subs = {}
    for t in tasks:
        if t.sub:
            subs.setdefault(t.sub, []).append(t)
    if subs:
        adv["subs"] = [{"子計畫": k, "作業數": len(v), "開始": cal.start_date(min(v, key=lambda x: x.es)),
                        "完成": cal.finish_date(max(v, key=lambda x: x.ef)),
                        "工期": max(t.ef for t in v) - min(t.es for t in v),
                        "要徑作業": "、".join(t.id for t in v if t.critical) or "—",
                        "介面": "、".join(sorted({f"{l.pred}→{t.id}" for t in v for l in t.preds
                                                  if next((x.sub for x in tasks if x.id == l.pred), k) != k})) or "—"}
                       for k, v in subs.items()]
    return adv


def cmd_plan(a):
    from exporters import write_msp_xml, write_plan_html, write_plan_xlsx
    from tracking import save_baseline

    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    tasks, cal, total, issues, meta, caps = prepare(a)
    if cal is None:
        from core import WorkCalendar as WC

        meta["workdays_label"] = "（尚未排程）"
        write_plan_xlsx(out / "進度計畫.xlsx", tasks, WC(dt.date.today(), {1, 2, 3, 4, 5}, set()), 0, issues, meta)
        print("⚠ 尚有待確認資料，已輸出工期計算表與待確認清單，未進行排程：")
        for i in issues:
            if i["等級"] == PENDING:
                print(f"  - [{i['作業ID']}] {i['欄位']}：{i['問題']}")
        print(f"檔案：{out / '進度計畫.xlsx'}")
        return 2
    if a.contract_days and total > a.contract_days:
        issues.insert(0, {"作業ID": "—", "作業名稱": "合約工期", "欄位": "總工期",
                          "問題": f"計算總工期 {total} 工作日，超過合約 {a.contract_days} 工作日 {total - a.contract_days} 天",
                          "等級": "複核"})
    adv = advanced(tasks, cal, total, issues, meta, caps, a)
    meta["contract_days"] = a.contract_days
    meta["network"] = getattr(a, "network", "aon")
    write_plan_xlsx(out / "進度計畫.xlsx", tasks, cal, total, issues, meta, adv)
    write_msp_xml(out / "進度計畫_MSProject.xml", tasks, cal, meta)
    write_plan_html(out / "進度計畫報告.html", tasks, cal, total, issues, meta, adv)
    save_baseline(out / "基準計畫.json", tasks, cal, total, meta)

    chains = critical_chains(tasks)
    print(f"專案：{meta['project']}（工期估計：{meta['method_zh']}）")
    print(f"作業 {len(tasks)} 項｜總工期 {total} 個工作日｜{cal.start} → {cal.day(max(total - 1, 0))}（{meta['workdays_label']}）")
    print("要徑：" + "；".join("→".join(c) for c in chains))
    print("\nID  作業                工期  ES  EF  LS  LF  TF  要徑")
    for t in sorted(tasks, key=lambda x: (x.es, x.ef)):
        es = t.es + 1 if t.duration else t.es
        ls = t.ls + 1 if t.duration else t.ls
        print(f"{t.id:<3} {t.name[:10]:<12}{t.duration:>4}{es:>4}{t.ef:>4}{ls:>4}{t.lf:>4}{t.tf:>4}  {'是' if t.critical else '否'}")
    from core import parallel_groups

    groups = parallel_groups(tasks)
    print("平行作業：" + ("；".join("、".join(x.id for x in g) + f"（第 {g[0].es + 1}–{g[0].ef} 工作日）" for g in groups)
                          if groups else "無（沒有同時開始、同時結束的作業）"))
    if "aoa" in adv:
        print(f"\n箭線圖(AOA／ADM)：{len(adv['aoa'].order)} 個事件、{sum(1 for x in adv['aoa'].arcs if x.kind == 'act')} 條作業箭線、"
              f"{sum(1 for x in adv['aoa'].arcs if x.kind != 'act')} 條虛／時距／搭接箭線；總工期 {adv['aoa'].total:g}")
    for m in adv.get("milestones", []):
        tgt = f"，目標 {m['目標日期']}（{m['狀態']}，餘裕 {m['餘裕']} 天）" if m["目標日期"] else ""
        print(f"里程碑 {m['作業ID']} {m['里程碑']}：第 {m['累計工期']} 工作日 {m['預計日期']}{tgt}；要徑 {'→'.join(m['要徑'])}")
    r = adv.get("res")
    if r:
        for c in r["conflicts"]:
            names = "、".join(f"{t.id}{'(可調度 TF=' + str(t.tf) + ')' if t.tf > 0 else '(要徑)'}" for t in c["工項"])
            print(f"資源衝突：{c['資源']} 第 {c['起']}–{c['迄']} 天 需求 {c['需求峰值']:g} > 可用 {c['可用']:g}；工項 {names}")
        if "leveled" in r:
            lv = r["leveled"]
            mv = "、".join(f"{m['作業'].id} 延後 {m['延後']} 天{'（在浮時內）' if m['在浮時內'] else '（超出浮時）'}" for m in lv["moved"])
            print(f"資源平衡後總工期 {lv['total']}：{mv}")
    c = adv.get("cost")
    if c:
        print(f"成本工期：正常 {c['normal']['工期']} 天／直接成本 {c['normal']['直接成本']:,.0f}；"
              f"最短 {c['shortest']['工期']} 天／直接成本 {c['shortest']['直接成本']:,.0f}"
              + (f"；最低總成本 {c['best']['工期']} 天／{c['best']['總成本']:,.0f}" if c.get("best") else ""))
    if "pert" in adv:
        pr = adv["pert"]
        pt = f"；合約 {a.contract_days} 天內完工機率 {pr['p_target'] * 100:.1f}%" if "p_target" in pr else ""
        print(f"PERT：TE = {pr['TE']:.1f} 天，σ = {pr['sigma']:.2f}{pt}")
    if "mc" in adv:
        mc = adv["mc"]
        q = mc["quantiles"]
        pt = f"；合約內完工機率 {mc['p_target'] * 100:.1f}%" if "p_target" in mc else ""
        print(f"蒙地卡羅 {mc['runs']} 次：P50 {q[50]:.1f}、P80 {q[80]:.1f}、P90 {q[90]:.1f} 天{pt}")
    if issues:
        print(f"\n待確認／複核 {len(issues)} 項：")
        for i in issues:
            print(f"  - [{i['等級']}] {i['作業ID']} {i['欄位']}：{i['問題']}")
    print("\n輸出：")
    for f in ("進度計畫.xlsx", "進度計畫_MSProject.xml", "進度計畫報告.html", "基準計畫.json"):
        print(f"  {out / f}")
    return 0


def cmd_split(a):
    from subplans import split

    tasks, cal, total, issues, meta, caps = prepare(a)
    if cal is None:
        print("錯誤：主計畫仍有待確認資料或未提供開工日，無法排定介面作業日期", file=sys.stderr)
        return 2
    summary = split(a.input, tasks, cal, Path(a.out))
    print(f"主計畫總工期 {total} 工作日，拆成 {len(summary)} 個子計畫：")
    for s_ in summary:
        print(f"  {s_['子計畫']}：{s_['作業數']} 項（介面作業 {s_['介面作業']}）{s_['開始']} → {s_['完成']}，"
              f"{'含' if s_['含要徑作業'] else '不含'}要徑作業 → {s_['檔案']}")
    print("各子計畫可獨立用 plan 排程；介面作業的最早開始日取自主計畫，日期會與主計畫一致。")
    return 0


def cmd_merge(a):
    from subplans import merge

    res = merge(a.files, Path(a.out))
    print(f"已合併 {len(res['plans'])} 個子計畫（{'、'.join(res['plans'])}），共 {res['tasks']} 項作業 → {a.out}")
    print("作業ID " + ("已加上「子計畫代碼.」前綴（各子計畫 ID 有重複）" if res["prefixed"] else "維持原樣（無重複）"))
    for i in res["issues"]:
        print(f"  ⚠ {i}")
    print(f"下一步：python3 schedule.py plan {a.out} --start …")
    return 1 if any("找不到" in i for i in res["issues"]) else 0


# ================================================================ track

def cmd_track(a):
    from tracking import analyze, load_baseline, load_progress, remedies, write_tracking

    base, cal, total0, meta = load_baseline(a.baseline)
    by_id = {t.id: t for t in base}
    prog = load_progress(a.progress, by_id, cal)
    status = parse_date(a.date)
    s, fc_tasks, total1, rows = analyze(base, cal, total0, prog, status, a.warn, a.alert)
    rem = remedies(base, cal, prog, s, total0, total1, rows, a.max_crew_factor)
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    write_tracking(out, base, cal, total0, meta, prog, status, s, fc_tasks, total1, rows, rem)
    print(f"狀態日 {status}（第 {s} 個工作日）｜總工期 基準 {total0} → 預測 {total1} 工作日")
    for r in sorted(rows, key=lambda r: "高中低—".index(r["level"])):
        if r["level"] in ("高", "中"):
            act = "未回報" if r["actual"] is None else f"{r['actual'] * 100:.0f}%"
            print(f"  [{r['level']}] {r['task'].id} {r['task'].name}：計畫 {r['planned'] * 100:.0f}%／實際 {act}；{r['why']}")
    if rem:
        print(f"\n糾偏方案（針對 {rem['task'].id} {rem['task'].name}）：")
        for o in rem["options"]:
            print(f"  - {o['方案']}：{o['調整措施']} → 預計總工期 {o['預計總工期']} 天")
    print(f"\n輸出：\n  {out / '進度偏差分析.xlsx'}\n  {out / '進度預警報告.html'}")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(description="工程進度規劃助理（繁體中文）")
    sub = p.add_subparsers(dest="cmd", required=True)

    t = sub.add_parser("template", help="產生輸入範本")
    t.add_argument("out")
    t.add_argument("--blank", action="store_true", help="不含示範資料")

    i = sub.add_parser("inventory", help="資料索引表與缺失資訊清單")
    i.add_argument("folder")
    i.add_argument("--out", default="輸出")

    pl = sub.add_parser("plan", help="工期計算＋要徑＋匯出")
    pl.add_argument("input", help="作業清單 .xlsx 或 .csv")
    pl.add_argument("--start", help="開工日期 YYYY-MM-DD（未提供則只輸出工期計算與待確認清單）")
    pl.add_argument("--workdays", help="每週工作日，例 1-5、1-6（1=週一）")
    pl.add_argument("--holidays", help="假日：檔案路徑或以逗號分隔的日期")
    pl.add_argument("--makeup", help="補班日：檔案路徑或以逗號分隔的日期")
    pl.add_argument("--contract-days", type=int, help="合約工期（工作日），用於比對")
    pl.add_argument("--project", help="專案名稱")
    pl.add_argument("--method", choices=["single", "pert", "mc"], default="single",
                    help="工期估計：single 單時（預設）、pert 三時估計、mc 機率工時（蒙地卡羅）")
    pl.add_argument("--runs", type=int, default=2000, help="蒙地卡羅模擬次數，預設 2000")
    pl.add_argument("--indirect-cost", type=float, help="每日間接成本（與直接成本同單位），用於最低成本工期")
    pl.add_argument("--network", choices=["aon", "aoa"], default="aon",
                    help="報告預設顯示的網路圖：aon 節點圖（預設）、aoa 箭線圖；報告內可用切換鍵切換")
    pl.add_argument("--out", default="輸出")

    sp = sub.add_parser("split", help="主計畫依「子計畫」欄（或工項類別）拆成次計畫")
    sp.add_argument("input")
    sp.add_argument("--start", required=True)
    sp.add_argument("--workdays")
    sp.add_argument("--holidays")
    sp.add_argument("--makeup")
    sp.add_argument("--project")
    sp.add_argument("--contract-days", type=int)
    sp.add_argument("--method", choices=["single", "pert", "mc"], default="single")
    sp.add_argument("--out", default="輸出/子計畫")

    mg = sub.add_parser("merge", help="多個次計畫合併為一個主計畫")
    mg.add_argument("files", nargs="+")
    mg.add_argument("--out", default="主計畫_合併.xlsx")

    tr = sub.add_parser("track", help="進度追蹤、預警與糾偏")
    tr.add_argument("baseline", help="plan 產生的 基準計畫.json")
    tr.add_argument("progress", help="實際進度表 .xlsx（工作表『實際進度』）或 .csv")
    tr.add_argument("--date", required=True, help="狀態日 YYYY-MM-DD")
    tr.add_argument("--warn", type=float, default=5, help="中度預警偏差門檻（百分點），預設 5")
    tr.add_argument("--alert", type=float, default=15, help="高度預警偏差門檻（百分點），預設 15")
    tr.add_argument("--max-crew-factor", type=float, default=2.0, help="增派班組上限倍數（受作業面限制），預設 2")
    tr.add_argument("--out", default="輸出")

    a = p.parse_args(argv)
    try:
        return {"template": cmd_template, "inventory": cmd_inventory, "plan": cmd_plan,
                "split": cmd_split, "merge": cmd_merge, "track": cmd_track}[a.cmd](a) or 0
    except ScheduleError as e:
        print(f"錯誤：{e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
