#!/usr/bin/env python3
"""工程進度規劃助理 — 命令列工具

子命令：
  template   產生輸入範本（任務清單＋實際進度＋填寫說明，附跨河橋梁示範資料）
  inventory  掃描專案資料夾，產出資料索引表與缺失資訊清單
  plan       工期計算 → 邏輯檢查 → CPM 關鍵線路 → Excel／Project XML／HTML 報告
  track      以基準計畫比對實際進度：偏差分析、預警分級、糾偏方案、預測橫道圖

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
DEMO = [
    # ID, WBS, 工作包, 名稱, 描述, 單位, 工程量, 日產能, 班組, 工期, 緊前, 要求, 來源
    ["A", "1.1", "施工準備", "施工準備及測量放樣", "控制點檢測、橋軸線與墩台放樣、工區佈置", "", "", "", "", 10, "",
     "放樣成果經監造複測", "施工計畫書 §2.1"],
    ["B", "1.2", "施工準備", "施工便道及河中圍堰", "施工便橋、鋼板樁圍堰與河道導流（枯水期）", "", "", "", "", 15, "A",
     "圍堰水密、導流斷面符合水利審查", "施工計畫書 §2.3；河川公地使用許可"],
    ["C", "2.1", "下部結構", "基樁施工", "全套管基樁 Φ1.5 m，橋台 2×8 支、橋墩 2×10 支", "支", 36, 1, 2, "", "B",
     "樁長、垂直度、完整性試驗合格", "工程數量表 第3項；基樁班組產能統計"],
    ["D", "2.2", "下部結構", "樁帽施工", "開挖、樁頭打除、鋼筋模板、混凝土澆置", "座", 4, 0.25, 1, "", "C SS+6, C FF+4",
     "混凝土強度、尺寸符合設計", "工程數量表 第5項；施工計畫書 §3.2 搭接"],
    ["E", "2.3", "下部結構", "橋墩及橋台身施工", "墩柱、帽梁、橋台牆身與支承墊", "座", 4, 0.2, 1, "", "D SS+8, D FF+5",
     "墩柱垂直度、支承墊高程", "工程數量表 第6項；施工計畫書 §3.3"],
    ["F", "3.1", "上部結構", "預力I型梁預鑄", "預鑄場製作 3 跨 × 5 支 = 15 支、養護與預力施拉", "支", 15, 0.5, 1, "", "A",
     "預力施拉紀錄、梁體外觀", "工程數量表 第8項；預鑄場產能統計"],
    ["G", "3.2", "上部結構", "預力梁吊裝", "雙吊車抬吊架設", "支", 15, 3, 1, "", "E, F FS+7",
     "吊裝計畫審查、支承座定位", "吊裝計畫書；吊裝班組產能統計"],
    ["H", "3.3", "上部結構", "橋面板及橫隔梁", "120 m × 13 m 場鑄橋面板", "m²", 1560, 60, 2, "", "G",
     "橋面高程、平整度", "工程數量表 第10項；施工計畫書 §4.2"],
    ["I", "4.1", "附屬工程", "引道填築及擋土牆", "兩端引道填土與加勁擋土牆", "", "", "", "", 20, "E",
     "壓實度試驗合格", "施工計畫書 §5.1"],
    ["J", "4.2", "附屬工程", "伸縮縫、護欄及排水", "兩側護欄 2 × 120 m，含伸縮縫與排水孔", "m", 240, 20, 1, "", "H FS+7",
     "護欄線形、伸縮縫間隙", "工程數量表 第12項；橋面板養護 7 天（施工規範）"],
    ["K", "4.3", "附屬工程", "橋面瀝青鋪裝", "AC 鋪面 5 cm", "m²", 1560, 800, 1, "", "J, I",
     "厚度、平整度、壓實度", "工程數量表 第14項"],
    ["L", "5.1", "驗收移交", "載重試驗及竣工驗收", "靜載試驗、竣工查驗", "", "", "", "", 5, "K",
     "試驗報告與竣工資料齊全", "契約 第18條 驗收規定"],
    ["M", "5.2", "驗收移交", "通車移交里程碑", "通車、移交管理機關", "", "", "", "", 0, "L",
     "移交清冊完成", "契約 第7條 工期節點"],
]
# 狀態日 2027-02-18（每週工作 6 天）的回報：基樁進度落後、預鑄梁略慢
PROGRESS_DEMO = [
    ["A", "", 100, "2027-01-04", "2027-01-14", ""],
    ["B", "", 100, "2027-01-15", "2027-02-01", ""],
    ["C", 18, "", "2027-02-02", "", "卵礫石層鑽掘緩慢，套管機故障停機 3 天"],
    ["D", 2, "", "2027-02-09", "", ""],
    ["F", 13, "", "2027-01-15", "", "鋼腱到貨延遲"],
]


def cmd_template(a):
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation

    wb = openpyxl.Workbook()
    head = PatternFill("solid", fgColor="FBEDE7")
    ws = wb.active
    ws.title = "任務清單"
    hdr = ["任務ID", "WBS編碼", "工作包", "任務名稱", "任務描述", "單位", "工程量", "班組日產能", "班組數量",
           "工期", "緊前任務", "任務要求", "資料來源", "備註"]
    ws.append(hdr)
    for r in ([] if a.blank else DEMO):
        ws.append(r + [""])
    for c in ws[1]:
        c.font, c.fill = Font(bold=True), head
        c.alignment = Alignment(horizontal="center")
    for col, w in zip("ABCDEFGHIJKLMN", [7, 8, 10, 18, 24, 6, 8, 10, 8, 6, 12, 22, 32, 18]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"

    ws = wb.create_sheet("實際進度")
    ws.append(["任務ID", "實際完成量", "完成百分比", "實際開始日", "實際完成日", "備註"])
    for r in ([] if a.blank else PROGRESS_DEMO):
        ws.append(r)
    for c in ws[1]:
        c.font, c.fill = Font(bold=True), head
    for col, w in zip("ABCDEF", [8, 11, 11, 12, 12, 24]):
        ws.column_dimensions[col].width = w

    ws = wb.create_sheet("填寫說明")
    notes = [
        ("欄位", "說明"),
        ("任務ID", "唯一代碼，可用 A、B… 或 01、02…；不可重複"),
        ("WBS編碼／工作包", "依專業或區域拆解，例 2.1／安裝施工；工作包會成為 Project 的摘要任務"),
        ("工程量／單位", "取自工程量清單；沒有依據請填「待確認」，不要估"),
        ("班組日產能", "單一班組每工作日完成量（與工程量同單位），依歷史資料或施工方案"),
        ("班組數量", "同時投入的班組數"),
        ("工期", "可直接填工作日數；留空時自動計算：工程量 ÷（班組日產能 × 班組數量），無條件進位。里程碑填 0"),
        ("緊前任務", "多個以逗號分隔；預設 FS。可寫 B SS+2、C FF-1、D SF（FS 完成-開始／SS 開始-開始／FF 完成-完成／SF 開始-完成）"),
        ("資料來源", "每個數字的出處（檔名＋頁次/條次），供來源追溯表使用"),
        ("實際進度表", "填「實際完成量」或「完成百分比」擇一；已完工請填實際完成日"),
    ]
    for r in notes:
        ws.append(r)
    ws["A1"].font = ws["B1"].font = Font(bold=True)
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 100
    dv = DataValidation(type="list", formula1='"FS,SS,FF,SF"', allow_blank=True)
    wb["任務清單"].add_data_validation(dv)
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
    "施工組織設計": "缺少施工順序與搭接依據，邏輯關係需人工確認",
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
        issues.append({"任務ID": "—", "任務名稱": "工作日曆", "欄位": "工作日",
                       "問題": "未指定每週工作日，暫採週一至週五，待確認", "等級": PENDING})
    hol = parse_dates(a.holidays)
    if not a.holidays:
        issues.append({"任務ID": "—", "任務名稱": "工作日曆", "欄位": "假日",
                       "問題": "未提供國定假日／停工日清單，日曆未排除任何假日，待確認", "等級": PENDING})
    cal = WorkCalendar(parse_date(a.start), wd, hol, parse_dates(getattr(a, "makeup", None)))
    return cal, issues


def cmd_plan(a):
    from exporters import write_msp_xml, write_plan_html, write_plan_xlsx
    from tracking import save_baseline

    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    tasks = load_tasks(a.input)
    issues = compute_durations(tasks)
    topo_order(tasks)  # 先檢查閉環
    issues += logic_checks(tasks)
    if not a.start:
        issues.insert(0, {"任務ID": "—", "任務名稱": "開工日期", "欄位": "開工日",
                          "問題": "未提供開工日期，無法換算日曆日期（不自行假設）", "等級": PENDING})
    meta = {"project": a.project or Path(a.input).stem}
    pending = [t for t in tasks if t.duration is None]
    if pending or not a.start:
        import openpyxl  # noqa: F401
        from core import WorkCalendar as WC

        cal = WC(dt.date.today(), {1, 2, 3, 4, 5}, set())
        meta["workdays_label"] = "（尚未排程）"
        write_plan_xlsx(out / "進度計畫.xlsx", tasks, cal, 0, issues, meta)
        print("⚠ 尚有待確認資料，已輸出工期計算表與待確認清單，未進行排程：")
        for i in issues:
            if i["等級"] == PENDING:
                print(f"  - [{i['任務ID']}] {i['欄位']}：{i['問題']}")
        print(f"檔案：{out / '進度計畫.xlsx'}")
        return 2
    cal, cal_issues = build_calendar(a)
    issues = cal_issues + issues
    meta["workdays_label"] = workdays_label(cal.workdays)
    total = cpm(tasks)
    if a.contract_days and total > a.contract_days:
        issues.insert(0, {"任務ID": "—", "任務名稱": "合約工期", "欄位": "總工期",
                          "問題": f"計算總工期 {total} 工作日，超過合約 {a.contract_days} 工作日 {total - a.contract_days} 天",
                          "等級": "複核"})
    write_plan_xlsx(out / "進度計畫.xlsx", tasks, cal, total, issues, meta)
    write_msp_xml(out / "進度計畫_MSProject.xml", tasks, cal, meta)
    write_plan_html(out / "進度計畫報告.html", tasks, cal, total, issues, meta)
    save_baseline(out / "基準計畫.json", tasks, cal, total, meta)

    chains = critical_chains(tasks)
    print(f"專案：{meta['project']}")
    print(f"任務 {len(tasks)} 項｜總工期 {total} 個工作日｜{cal.start} → {cal.day(total - 1)}（{meta['workdays_label']}）")
    print("關鍵線路：" + "；".join("→".join(c) for c in chains))
    print("\nID  任務                工期  ES  EF  LS  LF  TF  關鍵")
    for t in sorted(tasks, key=lambda x: (x.es, x.ef)):
        es = t.es + 1 if t.duration else t.es
        ls = t.ls + 1 if t.duration else t.ls
        print(f"{t.id:<3} {t.name[:10]:<12}{t.duration:>4}{es:>4}{t.ef:>4}{ls:>4}{t.lf:>4}{t.tf:>4}  {'是' if t.critical else '否'}")
    if issues:
        print(f"\n待確認／複核 {len(issues)} 項：")
        for i in issues:
            print(f"  - [{i['等級']}] {i['任務ID']} {i['欄位']}：{i['問題']}")
    print("\n輸出：")
    for f in ("進度計畫.xlsx", "進度計畫_MSProject.xml", "進度計畫報告.html", "基準計畫.json"):
        print(f"  {out / f}")
    return 0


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

    pl = sub.add_parser("plan", help="工期計算＋關鍵線路＋匯出")
    pl.add_argument("input", help="任務清單 .xlsx 或 .csv")
    pl.add_argument("--start", help="開工日期 YYYY-MM-DD（未提供則只輸出工期計算與待確認清單）")
    pl.add_argument("--workdays", help="每週工作日，例 1-5、1-6（1=週一）")
    pl.add_argument("--holidays", help="假日：檔案路徑或以逗號分隔的日期")
    pl.add_argument("--makeup", help="補班日：檔案路徑或以逗號分隔的日期")
    pl.add_argument("--contract-days", type=int, help="合約工期（工作日），用於比對")
    pl.add_argument("--project", help="專案名稱")
    pl.add_argument("--out", default="輸出")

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
                "track": cmd_track}[a.cmd](a) or 0
    except ScheduleError as e:
        print(f"錯誤：{e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
