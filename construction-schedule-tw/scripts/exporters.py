"""輸出模組：Excel 進度計畫、Microsoft Project XML、HTML 報告（甘特圖＋網路圖）。"""
from __future__ import annotations

import datetime as dt
import html
from pathlib import Path
from xml.sax.saxutils import escape

from core import PENDING, REL_ZH, Task, WorkCalendar, critical_chains, parallel_groups, parallel_map

ACCENT = "C8553D"      # 要徑作業
ACCENT_SOFT = "F6D5CB"
NORMAL = "7B8FA6"      # 非要徑作業
FLOAT = "E3E8EE"       # 浮時
HEAD = "FBEDE7"


# ================================================================= Excel

def write_plan_xlsx(path: Path, tasks: list[Task], cal: WorkCalendar, total: int,
                    issues: list[dict], meta: dict, adv: dict | None = None) -> None:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    thin = Side(style="thin", color="DDDDDD")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hfill = PatternFill("solid", fgColor=HEAD)
    bold = Font(bold=True)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    wrap = Alignment(vertical="center", wrap_text=True)

    def table(ws, headers, rows, widths=None, start_row=1):
        for j, h in enumerate(headers, 1):
            c = ws.cell(start_row, j, h)
            c.font, c.fill, c.alignment, c.border = bold, hfill, center, border
        for i, r in enumerate(rows, start_row + 1):
            for j, v in enumerate(r, 1):
                c = ws.cell(i, j, v)
                c.border, c.alignment = border, wrap
        if widths:
            for j, w in enumerate(widths, 1):
                ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = ws.cell(start_row + 1, 1)

    sched = tasks[0].duration is not None and all(t.duration is not None for t in tasks)

    # 1. 摘要
    ws = wb.active
    ws.title = "摘要"
    ws["A1"] = meta.get("project", "施工進度計畫")
    ws["A1"].font = Font(bold=True, size=16)
    rows = [
        ("作業數", len(tasks)),
        ("工項類別數", len({t.package for t in tasks if t.package}) or "—"),
        ("開工日期", cal.start.isoformat()),
        ("工作日設定", meta.get("workdays_label", "")),
        ("排除假日數", len(cal.holidays)),
    ]
    if sched:
        chains = critical_chains(tasks)
        rows += [
            ("總工期（工作日）", total),
            ("預計完工日", cal.day(max(total - 1, 0)).isoformat()),
            ("要徑", "；".join("→".join(c) for c in chains)),
        ]
    rows += [("待確認／複核事項", len(issues)), ("產出時間", dt.datetime.now().strftime("%Y-%m-%d %H:%M"))]
    for i, (k, v) in enumerate(rows, 3):
        ws.cell(i, 1, k).font = bold
        ws.cell(i, 2, v)
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 60

    # 2. WBS 作業清單
    ws = wb.create_sheet("WBS作業清單")
    table(ws, ["作業ID", "WBS編碼", "工項類別", "作業名稱", "作業描述", "單位", "工程量",
               "先行作業", "作業要求", "資料來源"],
          [[t.id, t.wbs, t.package, t.name, t.desc, t.unit,
            t.qty if t.qty is not None else ("—" if not t.unit else PENDING),
            ",".join(l.label() for l in t.preds) or "—", t.requirement, t.source or PENDING]
           for t in tasks],
          [8, 10, 12, 18, 24, 6, 10, 14, 24, 28])

    # 3. 工期計算表
    ws = wb.create_sheet("工期計算表")
    hdr = ["作業ID", "作業名稱", "工程量", "單位", "班組日產能", "班組數量", "計算工期(未進位)",
           "採用工期(工作日)", "計算依據"]
    rows = []
    for t in tasks:
        rows.append([t.id, t.name,
                     t.qty if t.qty is not None else "—",
                     t.unit or "—",
                     t.rate if t.rate is not None else "—",
                     t.crews if t.crews is not None else "—",
                     round(t.raw_duration, 2) if t.raw_duration is not None else PENDING,
                     t.duration if t.duration is not None else PENDING,
                     t.duration_basis])
    table(ws, hdr, rows, [8, 18, 10, 6, 11, 9, 14, 14, 46])
    ws.cell(len(rows) + 3, 1, "公式：施工工期 = 工程量 ÷（班組日產能 × 班組數量），無條件進位到整工作日").font = Font(italic=True, color="888888")

    if sched:
        # 4. 進度計算表（CPM）
        ws = wb.create_sheet("要徑計算")
        hdr = ["作業ID", "作業名稱", "工期", "先行作業", "ES", "EF", "LS", "LF", "TF總浮時",
               "FF自由浮時", "開始日期", "完成日期", "要徑作業", "平行作業"]
        par = parallel_map(tasks)
        rows = []
        for t in sorted(tasks, key=lambda x: (x.es, x.ef)):
            rows.append([t.id, t.name, t.duration, ",".join(l.label() for l in t.preds) or "—",
                         t.es + 1 if t.duration else t.es, t.ef, t.ls + 1 if t.duration else t.ls, t.lf,
                         t.tf, t.ff, cal.start_date(t).isoformat(), cal.finish_date(t).isoformat(),
                         "是" if t.critical else "否", "、".join(par.get(t.id, [])) or "—"])
        table(ws, hdr, rows, [8, 18, 6, 14, 6, 6, 6, 6, 9, 10, 12, 12, 9, 12])
        for i, t in enumerate(sorted(tasks, key=lambda x: (x.es, x.ef)), 2):
            if t.critical:
                for j in range(1, len(hdr) + 1):
                    ws.cell(i, j).fill = PatternFill("solid", fgColor="FCE9E3")
        n = len(rows) + 3
        ws.cell(n, 1, "說明：ES/EF/LS/LF 為第幾個工作日（ES、LS 為開始當日，EF、LF 為完成當日）；TF=0 為要徑作業；同時開始、同時結束的作業為平行作業。").font = Font(italic=True, color="888888")

        # 5. 甘特圖
        ws = wb.create_sheet("甘特圖")
        fixed = ["作業ID", "作業名稱", "工期"]
        days = min(total, 400)
        for j, h in enumerate(fixed, 1):
            c = ws.cell(2, j, h)
            c.font, c.fill, c.alignment, c.border = bold, hfill, center, border
            ws.merge_cells(start_row=1, start_column=j, end_row=2, end_column=j)
            ws.cell(1, j, h).font = bold
        for k in range(days):
            col = len(fixed) + 1 + k
            d = cal.day(k)
            c1 = ws.cell(1, col, k + 1)
            c2 = ws.cell(2, col, f"{d.month}/{d.day}")
            for c in (c1, c2):
                c.alignment, c.fill, c.border = center, hfill, border
                c.font = Font(size=8, bold=c is c1)
            ws.column_dimensions[get_column_letter(col)].width = 4.2
        ws.column_dimensions["A"].width = 7
        ws.column_dimensions["B"].width = 18
        ws.column_dimensions["C"].width = 5
        crit_fill = PatternFill("solid", fgColor=ACCENT)
        norm_fill = PatternFill("solid", fgColor=NORMAL)
        float_fill = PatternFill("solid", fgColor=FLOAT)
        ordered = sorted(tasks, key=lambda x: (x.es, x.ef))
        for i, t in enumerate(ordered, 3):
            ws.cell(i, 1, t.id).border = border
            ws.cell(i, 2, t.name).border = border
            ws.cell(i, 3, t.duration).border = border
            for k in range(days):
                c = ws.cell(i, len(fixed) + 1 + k)
                c.border = border
                if t.duration and t.es <= k < t.ef:
                    c.fill = crit_fill if t.critical else norm_fill
                elif t.duration and t.ef <= k < t.ef + t.tf:
                    c.fill = float_fill
                elif not t.duration and k == max(t.es - 1, 0):
                    c.value = "◆"
                    c.font = Font(color=ACCENT if t.critical else NORMAL, bold=True)
                    c.alignment = center
        ws.freeze_panes = "D3"
        r = len(ordered) + 4
        ws.cell(r, 2, "圖例：紅色＝要徑作業、灰藍＝非要徑作業、淺灰＝總浮時、◆＝里程碑").font = Font(italic=True, color="888888")

        # 6. Project 匯入表
        ws = wb.create_sheet("Project匯入表")
        rowno = {t.id: i for i, t in enumerate(tasks, 1)}
        rows = []
        for t in tasks:
            preds = []
            for l in t.preds:
                s = str(rowno[l.pred])
                if l.type != "FS" or l.lag:
                    s += l.type
                if l.lag:
                    s += f"{l.lag:+d}d"
                preds.append(s)
            rows.append([rowno[t.id], t.name, f"{t.duration}d" if t.duration else "0d",
                         cal.start_date(t).isoformat(), cal.finish_date(t).isoformat(),
                         ",".join(preds), t.wbs or t.id, t.id])
        table(ws, ["識別碼", "名稱", "工期", "開始時間", "完成時間", "先行作業", "WBS", "文字1(原作業ID)"],
              rows, [8, 20, 8, 12, 12, 16, 10, 14])
        ws.cell(len(rows) + 3, 1, "先行作業欄採 Project 語法（列號＋關係＋搭接，如 3SS+2d）。中文版 Project 若無法辨識，請改用同資料夾的 .xml 檔直接開啟。").font = Font(italic=True, color="888888")

    if sched and adv:
        from exporters_adv import add_xlsx_sheets

        add_xlsx_sheets(wb, table, tasks, cal, total, meta, adv)

    # 7. 待確認清單
    ws = wb.create_sheet("待確認與複核")
    table(ws, ["作業ID", "作業名稱", "欄位", "問題", "等級"],
          [[i["作業ID"], i["作業名稱"], i["欄位"], i["問題"], i["等級"]] for i in issues]
          or [["—", "—", "—", "沒有待確認事項", "—"]],
          [12, 18, 16, 60, 8])

    # 8. 來源追溯表
    ws = wb.create_sheet("來源追溯表")
    rows = []
    for t in tasks:
        for label, val in (("工程量", t.qty), ("班組日產能", t.rate), ("班組數量", t.crews),
                           ("工期", t.duration)):
            if val is None and label != "工期":
                continue
            rows.append([t.id, t.name, label, val if val is not None else PENDING,
                         t.source or PENDING,
                         "計算值" if label == "工期" and t.duration_basis not in ("直接填入工期", PENDING) else "引用值"])
    table(ws, ["作業ID", "作業名稱", "數據項", "數值", "資料來源", "性質"], rows, [8, 18, 12, 10, 40, 10])

    wb.save(path)


# ================================================================= MS Project XML (MSPDI)

def write_msp_xml(path: Path, tasks: list[Task], cal: WorkCalendar, meta: dict) -> None:
    """輸出 Microsoft Project 可直接開啟的 XML（MSPDI）。

    依工項類別建立摘要作業；關係類型代碼：0=FF,1=FS,2=SF,3=SS。
    搭接單位為 1/10 分鐘（1 工作日＝8 小時＝4800）。
    """
    type_code = {"FF": 0, "FS": 1, "SF": 2, "SS": 3}
    minutes_week = 480 * len(cal.workdays)

    def dtfmt(d: dt.date, end=False):
        return f"{d.isoformat()}T{'17:00:00' if end else '08:00:00'}"

    uid = {t.id: i for i, t in enumerate(tasks, 1)}
    next_uid = len(tasks) + 1
    out = []
    a = out.append
    a('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    a('<Project xmlns="http://schemas.microsoft.com/project">')
    a("<SaveVersion>14</SaveVersion>")
    a(f"<Name>{escape(meta.get('project', '施工進度計畫'))}.xml</Name>")
    a(f"<Title>{escape(meta.get('project', '施工進度計畫'))}</Title>")
    a("<ScheduleFromStart>1</ScheduleFromStart>")
    a(f"<StartDate>{dtfmt(cal.start)}</StartDate>")
    a("<CriticalSlackLimit>0</CriticalSlackLimit>")  # 元素順序須符合 MSPDI 綱要
    a("<CurrencyDigits>0</CurrencyDigits><CurrencySymbol>NT$</CurrencySymbol><CurrencyCode>TWD</CurrencyCode>")  # CurrencyCode 為綱要必填
    a("<CalendarUID>1</CalendarUID>")
    a("<DefaultStartTime>08:00:00</DefaultStartTime><DefaultFinishTime>17:00:00</DefaultFinishTime>")
    a(f"<MinutesPerDay>480</MinutesPerDay><MinutesPerWeek>{minutes_week}</MinutesPerWeek>")
    a("<DaysPerMonth>20</DaysPerMonth><DurationFormat>7</DurationFormat><WorkFormat>2</WorkFormat>")
    a("<NewTasksAreManual>0</NewTasksAreManual>")
    # 日曆
    a("<Calendars><Calendar><UID>1</UID><Name>工程日曆</Name><IsBaseCalendar>1</IsBaseCalendar>"
      "<BaseCalendarUID>-1</BaseCalendarUID><WeekDays>")
    for daytype in range(1, 8):  # 1=週日 … 7=週六
        iso = 7 if daytype == 1 else daytype - 1
        if iso in cal.workdays:
            a(f"<WeekDay><DayType>{daytype}</DayType><DayWorking>1</DayWorking><WorkingTimes>"
              "<WorkingTime><FromTime>08:00:00</FromTime><ToTime>12:00:00</ToTime></WorkingTime>"
              "<WorkingTime><FromTime>13:00:00</FromTime><ToTime>17:00:00</ToTime></WorkingTime>"
              "</WorkingTimes></WeekDay>")
        else:
            a(f"<WeekDay><DayType>{daytype}</DayType><DayWorking>0</DayWorking></WeekDay>")
    for h in sorted(cal.holidays):
        a(f"<WeekDay><DayType>0</DayType><DayWorking>0</DayWorking><TimePeriod>"
          f"<FromDate>{h.isoformat()}T00:00:00</FromDate><ToDate>{h.isoformat()}T23:59:00</ToDate>"
          "</TimePeriod></WeekDay>")
    for d in sorted(cal.extra):  # 補班日（原為休息日、改為工作日）
        a(f"<WeekDay><DayType>0</DayType><DayWorking>1</DayWorking><TimePeriod>"
          f"<FromDate>{d.isoformat()}T00:00:00</FromDate><ToDate>{d.isoformat()}T23:59:00</ToDate></TimePeriod>"
          "<WorkingTimes><WorkingTime><FromTime>08:00:00</FromTime><ToTime>12:00:00</ToTime></WorkingTime>"
          "<WorkingTime><FromTime>13:00:00</FromTime><ToTime>17:00:00</ToTime></WorkingTime></WorkingTimes></WeekDay>")
    a("</WeekDays></Calendar></Calendars>")

    a("<Tasks>")
    seq = 0

    def task_xml(uid_, name, level, outline, start, finish, dur, milestone=False, summary=False,
                 links=(), notes="", wbs="", snet=None):
        nonlocal seq
        seq += 1
        x = [f"<Task><UID>{uid_}</UID><ID>{seq}</ID><Name>{escape(name)}</Name><Manual>0</Manual><Type>1</Type>"
             f"<IsNull>0</IsNull><WBS>{escape(wbs)}</WBS><OutlineNumber>{outline}</OutlineNumber>"
             f"<OutlineLevel>{level}</OutlineLevel><Start>{start}</Start><Finish>{finish}</Finish>"
             f"<Duration>PT{dur * 8}H0M0S</Duration><DurationFormat>7</DurationFormat>"
             f"<Milestone>{1 if milestone else 0}</Milestone><Summary>{1 if summary else 0}</Summary>"
             # 進度欄位（Project 存檔時都會寫入）：尚未開工，實際 0、剩餘＝工期
             f"<PercentComplete>0</PercentComplete><ActualDuration>PT0H0M0S</ActualDuration>"
             f"<RemainingDuration>PT{dur * 8}H0M0S</RemainingDuration>"
             # 4＝不早於…開始（最早開始日）；綱要順序為 ConstraintType → CalendarUID → ConstraintDate
             + (f"<ConstraintType>4</ConstraintType><CalendarUID>-1</CalendarUID><ConstraintDate>{snet}</ConstraintDate>"
                if snet else "<ConstraintType>0</ConstraintType><CalendarUID>-1</CalendarUID>")]
        if notes:
            x.append(f"<Notes>{escape(notes)}</Notes>")
        for p_uid, typ, lag in links:
            x.append(f"<PredecessorLink><PredecessorUID>{p_uid}</PredecessorUID><Type>{type_code[typ]}</Type>"
                     f"<CrossProject>0</CrossProject><LinkLag>{lag * 4800}</LinkLag><LagFormat>7</LagFormat>"
                     "</PredecessorLink>")
        x.append("</Task>")
        a("".join(x))

    def leaf(t: Task, level, outline):
        task_xml(uid[t.id], t.name, level, outline,
                 dtfmt(cal.start_date(t), end=not t.duration), dtfmt(cal.finish_date(t), end=True),
                 t.duration or 0, milestone=not t.duration,
                 links=[(uid[l.pred], l.type, l.lag) for l in t.preds],
                 notes=f"作業ID：{t.id}；工期依據：{t.duration_basis}；資料來源：{t.source or PENDING}",
                 wbs=t.wbs or t.id,
                 snet=dtfmt(cal.day(t.min_es)) if t.min_es and t.fixed is None else None)

    def summary(name, members, level, outline):
        nonlocal next_uid
        s_ = min(cal.start_date(t) for t in members)
        f_ = max(cal.finish_date(t) for t in members)
        span = max(t.ef for t in members) - min(t.es for t in members)
        task_xml(next_uid, name, level, outline, dtfmt(s_), dtfmt(f_, True), span, summary=True, wbs=outline)
        next_uid += 1

    def group(members, keys, level, prefix):
        """依 keys（子計畫 → 工項類別）逐層產生摘要作業。"""
        if not keys:
            for k, t in enumerate(members, 1):
                leaf(t, level, f"{prefix}{k}")
            return
        key, rest = keys[0], keys[1:]
        names = []
        for t in members:
            v = getattr(t, key)
            if v and v not in names:
                names.append(v)
        if not names:
            group(members, rest, level, prefix)
            return
        n = 0
        for nm in names:
            n += 1
            sub = [t for t in members if getattr(t, key) == nm]
            summary(nm, sub, level, f"{prefix}{n}")
            group(sub, rest, level + 1, f"{prefix}{n}.")
        for t in members:
            if not getattr(t, key):
                n += 1
                leaf(t, level, f"{prefix}{n}")

    group(tasks, ["sub", "package"], 1, "")
    a("</Tasks></Project>")
    path.write_text("\n".join(out), encoding="utf-8")


# ================================================================= SVG / HTML

CRIT_TAG = "<span class='tag h'>要徑</span>"

CSS = """
:root{--ink:#2b2522;--muted:#8a7f79;--line:#eadfd9;--accent:#c8553d;--soft:#fbede7;--norm:#7b8fa6;--bg:#fffaf7}
*{box-sizing:border-box}body{margin:0;font-family:"Noto Sans TC","PingFang TC","Microsoft JhengHei","WenQuanYi Zen Hei",sans-serif;color:var(--ink);background:var(--bg)}
main{max-width:1180px;margin:0 auto;padding:32px 24px 64px}
h1{font-size:28px;margin:0 0 4px}h1 em{font-style:normal;color:var(--accent)}
.sub{color:var(--muted);margin:0 0 24px}
h2{font-size:19px;margin:36px 0 12px;padding-left:10px;border-left:4px solid var(--accent)}
.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:12px}
.card{background:#fff;border:1px solid var(--line);border-radius:12px;padding:14px 16px}
.card b{display:block;font-size:30px;color:var(--accent);line-height:1.2}.card span{color:var(--muted);font-size:13px}
.card.wide b{font-size:20px;letter-spacing:.5px}
.panel{background:#fff;border:1px solid var(--line);border-radius:12px;padding:16px;overflow-x:auto}
table{border-collapse:collapse;width:100%;font-size:13px}th,td{border-bottom:1px solid var(--line);padding:6px 8px;text-align:left;white-space:nowrap}
th{background:var(--soft);font-weight:600}td.num,th.num{text-align:right}
tr.crit td:first-child{color:var(--accent);font-weight:700}
.tag{display:inline-block;padding:1px 8px;border-radius:10px;font-size:12px}
.tag.h{background:#f9d6cf;color:#a3341f}.tag.m{background:#fbeec5;color:#8a6400}.tag.l{background:#dcefdc;color:#2e6b2e}.tag.p{background:#eee;color:#555}
.note{color:var(--muted);font-size:12px;margin-top:8px}
.seg{display:inline-flex;border:1px solid var(--line);border-radius:10px;overflow:hidden;margin:0 0 10px;background:#fff}
.seg button{font:inherit;font-size:14px;padding:9px 16px;border:0;background:none;color:var(--ink);cursor:pointer}
.seg button+button{border-left:1px solid var(--line)}
.seg button[aria-selected=true]{background:var(--accent);color:#fff;font-weight:700}
.seg button:disabled{color:#bbb;cursor:not-allowed}
.seg button:focus-visible{outline:3px solid var(--accent);outline-offset:-3px}
.net-t{margin:0 0 8px;font-weight:700}
[hidden]{display:none!important}
@media print{.seg{display:none}.net[hidden]{display:block!important}}
details.panel summary{cursor:pointer;font-weight:600;margin-bottom:8px}
code{background:#f4ece8;padding:0 4px;border-radius:4px}
.legend{display:flex;gap:16px;font-size:12px;color:var(--muted);margin:6px 0 0}.legend i{display:inline-block;width:18px;height:8px;border-radius:2px;margin-right:4px;vertical-align:middle}
"""


def gantt_svg(tasks: list[Task], cal: WorkCalendar, total: int, actual: dict | None = None,
              status_idx: int | None = None) -> str:
    ordered = sorted(tasks, key=lambda x: (x.es, x.ef))
    left, top, row_h = 230, 46, 30
    day_w = max(8, min(36, 900 // max(total, 1)))
    w = left + day_w * total + 30
    h = top + row_h * len(ordered) + 20
    s = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}" font-size="12" '
         'font-family="Noto Sans TC,PingFang TC,Microsoft JhengHei,WenQuanYi Zen Hei,sans-serif">']
    step = 1 if day_w >= 22 else (2 if day_w >= 12 else 5)
    month_prev = None
    for k in range(total):
        x = left + k * day_w
        d = cal.day(k)
        if k % 2 == 0:
            s.append(f'<rect x="{x}" y="{top}" width="{day_w}" height="{h - top - 20}" fill="#fbf4f0"/>')
        if k % step == 0:
            s.append(f'<text x="{x + day_w / 2}" y="{top - 8}" text-anchor="middle" fill="#8a7f79" font-size="10">{k + 1}</text>')
            s.append(f'<text x="{x + day_w / 2}" y="{top - 22}" text-anchor="middle" fill="#b0a59f" font-size="9">{d.month}/{d.day}</text>')
        if d.month != month_prev:
            month_prev = d.month
    for i, t in enumerate(ordered):
        y = top + i * row_h
        s.append(f'<line x1="0" x2="{w}" y1="{y + row_h}" y2="{y + row_h}" stroke="#f0e6e1"/>')
        color = "#c8553d" if t.critical else "#7b8fa6"
        s.append(f'<text x="8" y="{y + 19}" fill="{color}" font-weight="700">{html.escape(t.id)}</text>')
        s.append(f'<text x="48" y="{y + 19}" fill="#2b2522">{html.escape(t.name[:12])}</text>')
        lbl = getattr(t, "label", None) or f"{t.duration}天"
        s.append(f'<text x="{left - 10}" y="{y + 19}" text-anchor="end" fill="#8a7f79">{lbl}</text>')
        done = getattr(t, "done", False)
        if done:
            color = "#a9b8c6"
        if t.duration or getattr(t, "disp_es", None) is not None:
            es = getattr(t, "disp_es", None)
            es = t.es if es is None else es
            span = t.ef - es
            x = left + es * day_w
            s.append(f'<rect x="{x + 1}" y="{y + 8}" width="{max(span * day_w - 2, 2)}" height="14" rx="3" fill="{color}"/>')
            if t.tf > 0 and not done:
                s.append(f'<rect x="{left + t.ef * day_w}" y="{y + 13}" width="{t.tf * day_w}" height="4" rx="2" fill="#d6dde5"/>')
            if actual and t.id in actual:
                pct = actual[t.id]
                s.append(f'<rect x="{x + 1}" y="{y + 23}" width="{max(0, (span * day_w - 2) * pct)}" height="4" fill="#2e7d4f"/>')
        else:
            x = left + t.es * day_w
            s.append(f'<path d="M{x} {y + 7} l8 8 l-8 8 l-8 -8z" fill="{color}"/>')
    if status_idx is not None:
        x = left + status_idx * day_w
        s.append(f'<line x1="{x}" x2="{x}" y1="{top - 4}" y2="{h - 20}" stroke="#2e7d4f" stroke-dasharray="4 3" stroke-width="1.5"/>')
        s.append(f'<text x="{x + 4}" y="{h - 6}" fill="#2e7d4f" font-size="11">狀態日</text>')
    s.append("</svg>")
    return "".join(s)


def network_svg(tasks: list[Task]) -> str:
    """節點圖(AON／PDM)：依邏輯層級分欄，要徑紅色粗線。"""
    by_id = {t.id: t for t in tasks}
    level: dict[str, int] = {}
    from core import topo_order

    for t in topo_order(tasks):
        level[t.id] = max([level[l.pred] + 1 for l in t.preds], default=0)
    cols: dict[int, list[Task]] = {}
    for t in tasks:
        cols.setdefault(level[t.id], []).append(t)
    for c in cols.values():
        c.sort(key=lambda t: (not t.critical, t.es))
    nw, nh, gx, gy = 150, 78, 70, 26
    maxrows = max(len(c) for c in cols.values())
    w = len(cols) * (nw + gx) + 20
    h = maxrows * (nh + gy) + 40
    pos = {}
    for c, items in cols.items():
        off = (maxrows - len(items)) * (nh + gy) / 2
        for r, t in enumerate(items):
            pos[t.id] = (20 + c * (nw + gx), 20 + off + r * (nh + gy))
    s = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}" font-size="11" '
         'font-family="Noto Sans TC,PingFang TC,Microsoft JhengHei,WenQuanYi Zen Hei,sans-serif">'
         '<defs><marker id="ar" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto">'
         '<path d="M0 0L10 5L0 10z" fill="#b9aca5"/></marker>'
         '<marker id="arc" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto">'
         '<path d="M0 0L10 5L0 10z" fill="#c8553d"/></marker></defs>']
    for t in tasks:
        groups: dict[str, list] = {}
        for l in t.preds:
            groups.setdefault(l.pred, []).append(l)
        for pid, links in groups.items():
            p = by_id[pid]
            x1, y1 = pos[p.id][0] + nw, pos[p.id][1] + nh / 2
            x2, y2 = pos[t.id][0], pos[t.id][1] + nh / 2
            crit = p.critical and t.critical and any(
                (l.type == "FS" and t.es == p.ef + l.lag) or (l.type == "SS" and t.es == p.es + l.lag)
                or (l.type == "FF" and t.ef == p.ef + l.lag) or (l.type == "SF" and t.ef == p.es + l.lag)
                for l in links)
            col = "#c8553d" if crit else "#b9aca5"
            mx = (x1 + x2) / 2
            s.append(f'<path d="M{x1} {y1} C{mx} {y1} {mx} {y2} {x2 - 2} {y2}" fill="none" stroke="{col}" '
                     f'stroke-width="{2.5 if crit else 1.3}" marker-end="url(#{"arc" if crit else "ar"})"/>')
            lbl = "／".join(f"{l.type}{f'{l.lag:+d}' if l.lag else ''}" for l in links
                           if l.type != "FS" or l.lag)
            if lbl:
                ly = (y1 + y2) / 2 - 6
                s.append(f'<rect x="{mx - 3.2 * len(lbl) - 4}" y="{ly - 11}" width="{6.4 * len(lbl) + 8}" height="15" rx="3" fill="#fff"/>')
                s.append(f'<text x="{mx}" y="{ly}" text-anchor="middle" fill="{col}" font-weight="700" font-size="10">{lbl}</text>')
    for t in tasks:
        x, y = pos[t.id]
        crit = t.critical
        stroke = "#c8553d" if crit else "#cbbdb6"
        head = "#c8553d" if crit else "#efe5e0"
        hc = "#fff" if crit else "#2b2522"
        s.append(f'<rect x="{x}" y="{y}" width="{nw}" height="{nh}" rx="8" fill="#fff" stroke="{stroke}" stroke-width="{2 if crit else 1}"/>')
        s.append(f'<path d="M{x} {y + 8} a8 8 0 0 1 8 -8 h{nw - 16} a8 8 0 0 1 8 8 v14 h-{nw}z" fill="{head}"/>')
        s.append(f'<text x="{x + 8}" y="{y + 16}" fill="{hc}" font-weight="700">{html.escape(t.id)}　{html.escape(t.name[:8])}</text>')
        es_d = t.es + 1 if t.duration else t.es
        ls_d = t.ls + 1 if t.duration else t.ls
        cells = [("ES", es_d), ("工期", t.duration), ("EF", t.ef), ("LS", ls_d), ("TF", t.tf), ("LF", t.lf)]
        cw = nw / 3
        for i, (k, v) in enumerate(cells):
            cx = x + (i % 3) * cw + cw / 2
            cy = y + 38 + (i // 3) * 24
            red = k == "TF" and t.tf == 0
            s.append(f'<text x="{cx}" y="{cy}" text-anchor="middle" fill="#a39893" font-size="9">{k}</text>')
            s.append(f'<text x="{cx}" y="{cy + 12}" text-anchor="middle" fill="{"#c8553d" if red else "#2b2522"}" font-weight="700">{v}</text>')
    s.append("</svg>")
    return "".join(s)


def write_plan_html(path: Path, tasks: list[Task], cal: WorkCalendar, total: int, issues: list[dict],
                    meta: dict, adv: dict | None = None) -> None:
    from exporters_adv import html_sections

    adv_cards, adv_html, aoa_html = html_sections(tasks, cal, total, meta, adv or {})
    net0 = meta.get("network", "aon") if aoa_html else "aon"
    sel = lambda k: 'aria-selected="true"' if k == net0 else 'aria-selected="false"'
    hid = lambda k: "" if k == net0 else " hidden"
    aoa_btn = (f'<button type="button" role="tab" data-net="aoa" {sel("aoa")}>箭線圖(AOA／ADM)</button>'
               if aoa_html else '<button type="button" role="tab" disabled title="無法轉換箭線圖">箭線圖(AOA／ADM)</button>')
    chains = critical_chains(tasks)
    pkgs = len({t.package for t in tasks if t.package})
    par = parallel_map(tasks)
    groups = parallel_groups(tasks)
    par_note = ("平行作業（同時開始、同時結束）：" + "；".join(
        "、".join(f"{x.id} {x.name}" for x in g) + f"（第 {g[0].es + 1}–{g[0].ef} 工作日）" for g in groups)
        if groups else "本計畫沒有平行作業（同時開始、同時結束的作業）。")
    rows = []
    for t in sorted(tasks, key=lambda x: (x.es, x.ef)):
        rows.append(
            f'<tr class="{"crit" if t.critical else ""}"><td>{html.escape(t.id)}</td><td>{html.escape(t.name)}</td>'
            f'<td class="num">{t.duration}</td><td>{html.escape(",".join(l.label() for l in t.preds) or "—")}</td>'
            f'<td class="num">{t.es + 1 if t.duration else t.es}</td><td class="num">{t.ef}</td>'
            f'<td class="num">{t.ls + 1 if t.duration else t.ls}</td><td class="num">{t.lf}</td>'
            f'<td class="num">{t.tf}</td><td class="num">{t.ff}</td>'
            f'<td>{cal.start_date(t).isoformat()}</td><td>{cal.finish_date(t).isoformat()}</td>'
            f'<td>{CRIT_TAG if t.critical else ""}</td><td>{html.escape("、".join(par.get(t.id, [])))}</td></tr>')
    dur_rows = "".join(
        f"<tr><td>{html.escape(t.id)}</td><td>{html.escape(t.name)}</td><td>{html.escape(t.duration_basis)}</td>"
        f"<td>{html.escape(t.source or PENDING)}</td></tr>" for t in tasks)
    iss = "".join(
        f"<tr><td>{html.escape(str(i['作業ID']))}</td><td>{html.escape(i['欄位'])}</td><td style='white-space:normal'>{html.escape(i['問題'])}</td>"
        f"<td><span class='tag {'p' if i['等級'] == PENDING else 'm'}'>{i['等級']}</span></td></tr>" for i in issues
    ) or "<tr><td colspan=4>沒有待確認事項</td></tr>"
    rel_note = "、".join(f"{k}＝{v}" for k, v in REL_ZH.items())
    doc = f"""<!DOCTYPE html><html lang="zh-Hant"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>{html.escape(meta.get('project', '施工進度計畫'))}｜進度計畫</title>
<style>{CSS}</style></head><body><main>
<h1>{html.escape(meta.get('project', '施工進度計畫'))}<em>｜施工進度計畫</em></h1>
<p class="sub">開工 {cal.start.isoformat()}・工期估計：{html.escape(meta.get("method_zh", "單時估計"))}・{html.escape(meta.get('workdays_label', ''))}・排除假日 {len(cal.holidays)} 天・產出 {dt.date.today().isoformat()}</p>
<div class="cards">
<div class="card"><b>{len(tasks)}</b><span>項施工作業</span></div>
<div class="card"><b>{total}</b><span>個工作日（總工期）</span></div>
<div class="card"><b>{pkgs or '—'}</b><span>個工項類別</span></div>
<div class="card"><b>{cal.day(max(total - 1, 0)).isoformat()}</b><span>預計完工日</span></div>
<div class="card wide"><b>{html.escape('；'.join('-'.join(c) for c in chains))}</b><span>要徑</span></div>
{adv_cards}</div>
<h2>甘特圖</h2><div class="panel">{gantt_svg(tasks, cal, total)}
<div class="legend"><span><i style="background:#c8553d"></i>要徑作業</span><span><i style="background:#7b8fa6"></i>非要徑作業</span><span><i style="background:#d6dde5"></i>總浮時</span><span>◆ 里程碑</span></div></div>
<h2>施工網路圖</h2>
<div class="seg" role="tablist" aria-label="網路圖表示法">
<button type="button" role="tab" data-net="aon" {sel("aon")}>節點圖(AON／PDM)</button>{aoa_btn}
</div>
<div class="panel net" id="net-aon"{hid("aon")}><p class="net-t">節點圖(AON／PDM)</p>{network_svg(tasks)}
<p class="note">節點內：ES 最早開始、EF 最早完成、LS 最遲開始、LF 最遲完成、TF 總浮時（工作日）。紅色粗線為要徑；連線標註非 FS 關係與搭接天數（{rel_note}）。</p></div>
<div class="panel net" id="net-aoa"{hid("aoa")}><p class="net-t">箭線圖(AOA／ADM)，時標</p>{aoa_html}</div>
<script>document.querySelectorAll('[data-net]').forEach(b=>b.addEventListener('click',()=>{{
document.querySelectorAll('[data-net]').forEach(x=>x.setAttribute('aria-selected',x===b));
document.querySelectorAll('.net').forEach(p=>p.hidden=p.id!=='net-'+b.dataset.net)}}))</script>
{adv_html}
<h2>要徑計算表</h2><div class="panel"><table><tr><th>ID</th><th>施工作業</th><th class="num">工期</th><th>先行</th><th class="num">ES</th><th class="num">EF</th><th class="num">LS</th><th class="num">LF</th><th class="num">TF</th><th class="num">FF</th><th>開始</th><th>完成</th><th></th><th>平行</th></tr>{''.join(rows)}</table><p class="note">{html.escape(par_note)}</p></div>
<h2>工期計算依據（{html.escape(meta.get('method_zh', '單時估計'))}）</h2><div class="panel"><table><tr><th>ID</th><th>作業</th><th>計算式</th><th>資料來源</th></tr>{dur_rows}</table></div>
<h2>待確認與複核事項</h2><div class="panel"><table><tr><th>作業</th><th>欄位</th><th>問題</th><th>等級</th></tr>{iss}</table>
<p class="note">沒有明確依據的資料一律標記「待確認」，不自行補造工程量、產能或開工日期。</p></div>
</main></body></html>"""
    path.write_text(doc, encoding="utf-8")
