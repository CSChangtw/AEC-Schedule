"""進階分析的輸出：Excel 工作表與 HTML 報告區塊（AOA、里程碑、資源、成本工期、工期估計、子計畫）。"""
from __future__ import annotations

import html

from core import Task, WorkCalendar

E = html.escape
TABLE = '<div class="panel"><table>{}</table>{}</div>'
PALETTE = ["#2a7f8f", "#7b8fa6", "#b08a2e", "#6a8f4e", "#8a5a9e", "#4f6d8f"]


def _tr(cells, cls=""):
    out = []
    for c in cells:
        if isinstance(c, tuple):
            out.append(f'<td class="{c[1]}">{c[0]}</td>')
        else:
            out.append(f"<td>{c}</td>")
    return f'<tr class="{cls}">' + "".join(out) + "</tr>"


def _th(cols):
    return "<tr>" + "".join(f'<th class="num">{c[1:]}</th>' if c.startswith("#") else f"<th>{c}</th>" for c in cols) + "</tr>"


def _num(v, nd=0):
    if v is None:
        return "—"
    return f"{v:,.{nd}f}"


# ================================================================ 直方圖

def bars_svg(values: list[float], cap: float | None = None, color="#7b8fa6", w=1100, h=120,
             label="", marks: dict | None = None, over_color="#c8553d", x0=1) -> str:
    n = max(len(values), 1)
    top = max(max(values, default=0), cap or 0, 1)
    pad_l, pad_b = 34, 18
    cw = (w - pad_l - 6) / n
    sy = (h - pad_b - 26) / top
    out = [f'<svg viewBox="0 0 {w} {h}" width="100%" style="min-width:640px" font-size="10" font-family="sans-serif">']
    out.append(f'<text x="2" y="11" fill="#2b2522" font-weight="700">{E(label)}</text>')
    for k in range(0, int(top) + 1, max(1, int(top) // 4 or 1)):
        y = h - pad_b - k * sy
        out.append(f'<line x1="{pad_l}" x2="{w - 6}" y1="{y:.1f}" y2="{y:.1f}" stroke="#f1e8e3"/>'
                   f'<text x="{pad_l - 4}" y="{y + 3:.1f}" text-anchor="end" fill="#8a7f79">{k}</text>')
    for i, v in enumerate(values):
        if v <= 0:
            continue
        c = over_color if cap is not None and v > cap + 1e-9 else color
        out.append(f'<rect x="{pad_l + i * cw:.1f}" y="{h - pad_b - v * sy:.1f}" width="{max(cw - 0.6, 0.6):.1f}" '
                   f'height="{v * sy:.1f}" fill="{c}"><title>第 {i + x0} 天：{v:g}</title></rect>')
    if cap is not None:
        y = h - pad_b - cap * sy
        out.append(f'<line x1="{pad_l}" x2="{w - 6}" y1="{y:.1f}" y2="{y:.1f}" stroke="#2b2522" stroke-dasharray="5 3"/>'
                   f'<text x="{w - 8}" y="{y - 3:.1f}" text-anchor="end" fill="#2b2522">可用 {cap:g}</text>')
    step = 10 if n <= 150 else 20
    for i in range(0, n, step):
        out.append(f'<text x="{pad_l + i * cw:.1f}" y="{h - 4}" fill="#8a7f79">{i + x0}</text>')
    for name, (x, col) in (marks or {}).items():
        xx = pad_l + (x - x0 + 0.5) * cw
        out.append(f'<line x1="{xx:.1f}" x2="{xx:.1f}" y1="12" y2="{h - pad_b}" stroke="{col}" stroke-dasharray="3 2"/>'
                   f'<text x="{xx + 3:.1f}" y="22" fill="{col}">{E(name)}</text>')
    out.append("</svg>")
    return "".join(out)


def curve_svg(steps: list[dict], w=760, h=240) -> str:
    """總成本—工期曲線（只畫總成本，以便看出最低點）；標出最低總成本與最短工期。"""
    pts = sorted((s["工期"], s["總成本"]) for s in steps if s.get("總成本") is not None)
    if len(pts) < 2:
        return ""
    lo, hi = min(p[1] for p in pts), max(p[1] for p in pts)
    pad = (hi - lo) * 0.15 or 1
    lo, hi = lo - pad, hi + pad
    x_lo, x_hi = pts[0][0], pts[-1][0]
    L, R, T, B = 64, 20, 24, 34
    X = lambda x: L + (x - x_lo) / ((x_hi - x_lo) or 1) * (w - L - R)
    Y = lambda y: T + (1 - (y - lo) / (hi - lo)) * (h - T - B)
    out = [f'<svg viewBox="0 0 {w} {h}" width="100%" style="max-width:{w}px" font-size="11" font-family="sans-serif">',
           f'<text x="{L}" y="12" fill="#2b2522" font-weight="700">總成本（直接＋間接）與總工期</text>']
    for k in range(5):
        y = lo + (hi - lo) * k / 4
        out.append(f'<line x1="{L}" x2="{w - R}" y1="{Y(y):.1f}" y2="{Y(y):.1f}" stroke="#f1e8e3"/>'
                   f'<text x="{L - 6}" y="{Y(y) + 4:.1f}" text-anchor="end" fill="#8a7f79">{y:,.0f}</text>')
    step = 1 if x_hi - x_lo <= 25 else 2
    for x in range(x_lo, x_hi + 1, step):
        out.append(f'<text x="{X(x):.1f}" y="{h - 18}" text-anchor="middle" fill="#8a7f79">{x}</text>')
    out.append(f'<text x="{(L + w - R) / 2}" y="{h - 3}" text-anchor="middle" fill="#8a7f79">總工期（工作日）</text>')
    out.append(f'<polyline fill="none" stroke="#7b8fa6" stroke-width="2" points="{" ".join(f"{X(a):.1f},{Y(b):.1f}" for a, b in pts)}"/>')
    best = min(pts, key=lambda p: (p[1], p[0]))
    for a, b in pts:
        out.append(f'<circle cx="{X(a):.1f}" cy="{Y(b):.1f}" r="2.6" fill="#7b8fa6"><title>{a} 天：{b:,.0f}</title></circle>')
    for (a, b), txt, col in ((best, "最低總成本", "#c8553d"), (pts[0], "最短工期", "#2b2522")):
        out.append(f'<circle cx="{X(a):.1f}" cy="{Y(b):.1f}" r="5" fill="{col}"/>'
                   f'<text x="{X(a) + (6 if a == x_lo else 0):.1f}" y="{Y(b) - 9:.1f}" text-anchor="{"start" if a == x_lo else "middle"}" fill="{col}" font-weight="700">{txt} {a} 天</text>')
    out.append("</svg>")
    return "".join(out)


# ================================================================ Excel

def add_xlsx_sheets(wb, table, tasks: list[Task], cal: WorkCalendar, total: int, meta: dict, adv: dict):
    if not adv:
        return
    a = adv.get("aoa")
    if a:
        ws = wb.create_sheet("AOA事件表")
        table(ws, ["事件編號", "最早時間 ET", "最遲時間 LT", "事件浮時", "要徑事件", "說明"],
              [[r["事件"], r["ET 最早時間"], r["LT 最遲時間"], r["事件浮時"], "是" if r["事件浮時"] <= 1e-9 else "", r["說明"]]
               for r in a.event_rows()], [10, 12, 12, 8, 10, 40])
        ws = wb.create_sheet("AOA作業表")
        table(ws, ["箭線(i,j)", "類型", "作業／關係", "工期／計算長度", "總浮時", "要徑"],
              [[r["箭線"], r["類型"], r["作業／關係"], r["時間"], r["總浮時"], r["要徑"]] for r in a.arc_rows()],
              [10, 10, 30, 8, 8, 8])
    ms = adv.get("milestones")
    if ms:
        ws = wb.create_sheet("里程碑")
        table(ws, ["作業ID", "里程碑", "累計工期(工作日)", "預計日期", "目標日期", "目標工作日", "餘裕(天)", "狀態", "總浮時", "里程碑要徑"],
              [[m["作業ID"], m["里程碑"], m["累計工期"], m["預計日期"].isoformat(),
                m["目標日期"].isoformat() if m["目標日期"] else "—", m["目標工作日"] if m["目標工作日"] is not None else "—",
                m["餘裕"] if m["餘裕"] is not None else "—", m["狀態"], m["總浮時"], "→".join(m["要徑"])] for m in ms],
              [8, 22, 14, 12, 12, 12, 10, 12, 8, 40])
    r = adv.get("res")
    if r:
        ws = wb.create_sheet("資源調度")
        rows = []
        for c in r["conflicts"]:
            for t in c["工項"]:
                rows.append([c["資源"], f"第 {c['起']}–{c['迄']} 天", c["需求峰值"], c["可用"], t.id, t.name,
                             t.resources[c["資源"]], t.tf, "可調度（在浮時內移動）" if t.tf > 0 else "要徑，不宜移動",
                             f"第 {t.es + 1}–{t.ls + 1} 天開工" if t.tf > 0 else "—"])
        table(ws, ["資源", "衝突期間", "需求峰值", "可用數量", "作業ID", "作業", "使用數量", "總浮時", "調度建議", "可移動開工範圍"],
              rows or [["—", "—", "—", "—", "—", "沒有資源衝突", "—", "—", "—", "—"]],
              [14, 14, 10, 10, 8, 20, 10, 8, 22, 18])
        start = len(rows or [0]) + 4
        ws.cell(start - 1, 1, "各資源使用工項")
        table(ws, ["資源", "可用數量", "作業ID", "作業", "使用數量", "ES", "LS", "總浮時", "可調度"],
              [[i["資源"], r["caps"].get(i["資源"], "待確認"), i["作業"].id, i["作業"].name, i["數量"],
                i["作業"].es + 1, i["作業"].ls + 1, i["作業"].tf, "是" if i["可調度"] else "否（要徑）"] for i in r["items"]],
              None, start_row=start)
        if "leveled" in r:
            lv = r["leveled"]
            s2 = start + len(r["items"]) + 3
            ws.cell(s2 - 1, 1, f"資源平衡結果：總工期 {total} → {lv['total']} 工作日")
            table(ws, ["作業ID", "作業", "延後(天)", "在浮時內"],
                  [[m["作業"].id, m["作業"].name, m["延後"], "是" if m["在浮時內"] else "否"] for m in lv["moved"]],
                  None, start_row=s2)
        ws = wb.create_sheet("資源負荷")
        prof = r["profile"]
        hdr = ["工作日", "日期"] + [f"{n}(可用{r['caps'].get(n, '?')})" for n in r["names"]]
        table(ws, hdr, [[d + 1, cal.day(d).isoformat()] + [prof[n][d] for n in r["names"]] for d in range(total)],
              [8, 12] + [16] * len(r["names"]))
    c = adv.get("cost")
    if c:
        ws = wb.create_sheet("成本工期")
        table(ws, ["步驟", "總工期", "本步趕工", "直接成本", "間接成本", "總成本", "要徑"],
              [[i, s["工期"], s["趕工"], s["直接成本"], s["間接成本"] if s["間接成本"] is not None else "待確認",
                s["總成本"] if s["總成本"] is not None else "待確認", "；".join("→".join(p) for p in s["要徑"])]
               for i, s in enumerate(c["steps"])],
              [6, 8, 30, 12, 12, 12, 60])
        n0 = len(c["steps"]) + 4
        ws.cell(n0 - 1, 1, "作業成本斜率（趕工每縮短 1 天增加的直接成本）")
        table(ws, ["作業ID", "作業", "正常工期", "正常成本", "趕工工期", "趕工成本", "成本斜率", "最低成本方案趕工", "最短工期方案趕工"],
              [[t.id, t.name, t.duration, t.cost, t.crash_dur, t.crash_cost, t.slope,
                (c["best"] or {}).get("crashed", {}).get(t.id, 0) if c.get("best") else "—",
                c["shortest"]["crashed"].get(t.id, 0)] for t in c.get("tasks", tasks) if t.slope is not None],
              None, start_row=n0)
    p = adv.get("pert")
    if p:
        ws = wb.create_sheet("工期估計")
        table(ws, ["作業ID", "作業", "樂觀 a", "最可能 m", "悲觀 b", "期望 te=(a+4m+b)/6", "σ=(b−a)/6", "變異數 σ²", "在 PERT 要徑上"],
              [[x["作業"].id, x["作業"].name, x["a"], x["m"], x["b"], round(x["te"], 2), round(x["sigma"], 3),
                round(x["var"], 3), "是" if x["on_path"] else ""] for x in p["rows"]],
              [8, 20, 8, 9, 8, 18, 10, 10, 12])
        k = len(p["rows"]) + 4
        lines = [("估計方法", meta.get("method_zh")), ("期望總工期 TE", round(p["TE"], 2)),
                 ("要徑標準差 σ", round(p["sigma"], 3)), ("PERT 要徑", "→".join(p["path"]))]
        lines += [(f"P{q} 工期", round(v, 1)) for q, v in p["quantiles"].items()]
        if "p_target" in p:
            lines.append((f"{p['target']} 天內完工機率（常態近似）", f"{p['p_target'] * 100:.1f}%"))
        mc = adv.get("mc")
        if mc:
            lines += [("蒙地卡羅次數", mc["runs"]), ("模擬平均", round(mc["mean"], 2))]
            lines += [(f"模擬 P{q}", round(v, 1)) for q, v in mc["quantiles"].items()]
            if "p_target" in mc:
                lines.append((f"{p['target']} 天內完工機率（模擬）", f"{mc['p_target'] * 100:.1f}%"))
        table(ws, ["項目", "數值"], [list(x) for x in lines], None, start_row=k)
        if mc:
            k2 = k + len(lines) + 3
            ws.cell(k2 - 1, 1, "要徑指標（模擬中位於要徑的比例）")
            table(ws, ["作業ID", "作業", "要徑指標"],
                  [[t.id, t.name, f"{v * 100:.0f}%"] for t, v in mc["criticality"]], None, start_row=k2)
    subs = adv.get("subs")
    if subs:
        ws = wb.create_sheet("子計畫")
        table(ws, ["子計畫", "作業數", "開始", "完成", "跨度(工作日)", "要徑作業", "跨子計畫介面"],
              [[s["子計畫"], s["作業數"], s["開始"].isoformat(), s["完成"].isoformat(), s["工期"], s["要徑作業"], s["介面"]]
               for s in subs], [14, 8, 12, 12, 12, 24, 40])


# ================================================================ HTML

def html_sections(tasks: list[Task], cal: WorkCalendar, total: int, meta: dict, adv: dict) -> tuple[str, str, str]:
    """回傳 (摘要卡片, 報告區塊, 箭線圖區塊)。"""
    if not adv:
        return "", "", ""
    cards, out, aoa_html = [], [], ""
    a = adv.get("aoa")
    if a:
        ev = "".join(_tr([r["事件"], (f'{r["ET 最早時間"]:g}', "num"), (f'{r["LT 最遲時間"]:g}', "num"),
                          (f'{r["事件浮時"]:g}', "num"), E(r["說明"])], "crit" if r["事件浮時"] <= 1e-9 else "")
                     for r in a.event_rows())
        arcs = "".join(_tr([E(r["箭線"]), r["類型"], E(r["作業／關係"]), (f'{r["時間"]:g}', "num"), (f'{r["總浮時"]:g}', "num")],
                           "crit" if r["要徑"] else "") for r in a.arc_rows())
        aoa_html = (
            f'{a.svg(cal)}'
            '<div class="legend"><span><i style="background:#c8553d"></i>要徑作業</span><span><i style="background:#7b8fa6"></i>非要徑作業</span>'
            '<span><i style="background:repeating-linear-gradient(90deg,#555 0 4px,transparent 4px 7px)"></i>虛作業（作業時間 0，只表示從屬關係）</span>'
            '<span><i style="background:repeating-linear-gradient(90deg,#2a7f8f 0 4px,transparent 4px 7px)"></i>搭接／時距箭線</span><span>◇ 里程碑事件</span></div>'
            '<p class="note">圓圈為事件（節點編號 i&lt;j），實箭線為作業，水平位置按事件最早時間 ET 排列。節點上方為 ET／LT。'
            '虛作業：作業時間為 0、以虛箭線表示，只表示從屬關係；平行作業（同時開始、同時結束）以虛作業區隔，避免兩條作業箭線共用同一對事件。'
            'SS、FF、SF 與搭接天數以青色虛線（時距箭線）表示，FF 畫在兩作業完成事件之間、SF 由開始事件連到完成事件，計算長度見作業表。</p>'
            f'<details><summary>事件表（{len(a.order)} 個）與作業表</summary><table>{_th(["事件", "#ET", "#LT", "#浮時", "說明"])}{ev}</table>'
            f'<br><table>{_th(["箭線 (i,j)", "類型", "作業／關係", "#工期／計算長度", "#總浮時"])}{arcs}</table></details>')
    ms = adv.get("milestones")
    if ms:
        rows = ""
        for m in ms:
            st = m["狀態"]
            tag = "l" if st == "符合" else ("h" if st.startswith("落後") else "p")
            rows += _tr([E(m["作業ID"]), E(m["里程碑"]), (m["累計工期"], "num"), m["預計日期"].isoformat(),
                         m["目標日期"].isoformat() if m["目標日期"] else "—",
                         (m["餘裕"] if m["餘裕"] is not None else "—", "num"), f"<span class='tag {tag}'>{E(st)}</span>",
                         (m["總浮時"], "num"), E(" → ".join(m["要徑"]))])
        out.append("<h2>里程碑工期與要徑</h2>" + TABLE.format(
            _th(["ID", "里程碑", "#累計工期", "預計日期", "目標日期", "#餘裕", "狀態", "#總浮時", "里程碑要徑（控制其日期的作業鏈）"]) + rows,
            '<p class="note">累計工期＝自開工至里程碑的工作日數；餘裕＝目標日的工作日序號 − 累計工期。里程碑要徑由里程碑往回追溯「時間被卡住」的先行作業，'
            '縮短這條鏈上的作業才能讓里程碑提前；整體總浮時可能因後續要徑而與餘裕不同。</p>'))
        late = [m for m in ms if m["餘裕"] is not None and m["餘裕"] < 0]
        cards.append(f'<div class="card"><b>{len(ms)}</b><span>個里程碑{"（" + str(len(late)) + " 個落後）" if late else "（全部符合目標）" if any(m["目標日期"] for m in ms) else ""}</span></div>')
    subs = adv.get("subs")
    if subs:
        rows = "".join(_tr([E(s["子計畫"]), (s["作業數"], "num"), s["開始"].isoformat(), s["完成"].isoformat(), (s["工期"], "num"),
                            E(s["要徑作業"]), E(s["介面"])]) for s in subs)
        out.append("<h2>主計畫與子計畫</h2>" + TABLE.format(
            _th(["子計畫", "#作業數", "開始", "完成", "#跨度", "要徑作業", "跨子計畫介面（先行→作業）"]) + rows,
            '<p class="note">以 <code>schedule.py split</code> 可把主計畫拆成各子計畫檔（介面作業以主計畫日期作為最早開始日）；'
            '以 <code>schedule.py merge</code> 可把多個子計畫合併回主計畫，介面作業會自動去除並接回真正的先行作業。</p>'))
    r = adv.get("res")
    if r:
        charts = ""
        for i, n in enumerate(r["names"]):
            charts += bars_svg(r["profile"][n], r["caps"].get(n), PALETTE[i % len(PALETTE)], label=f"{n}（每日需求）")
        crow = ""
        for c in r["conflicts"]:
            items = "、".join(
                (f"<b>{E(t.id)} {E(t.name)}</b>（可調度，TF={t.tf}，可於第 {t.es + 1}–{t.ls + 1} 天開工）" if t.tf > 0
                 else f"{E(t.id)} {E(t.name)}（要徑）") for t in c["工項"])
            crow += _tr([E(c["資源"]), f"第 {c['起']}–{c['迄']} 天", (f"{c['需求峰值']:g}", "num"), (f"{c['可用']:g}", "num"),
                         f"<span style='white-space:normal'>{items}</span>"])
        items = ""
        for it in sorted(r["items"], key=lambda x: (x["資源"], x["作業"].es)):
            t = it["作業"]
            items += _tr([E(it["資源"]), E(t.id), E(t.name), (f"{it['數量']:g}", "num"), (t.es + 1, "num"), (t.ls + 1, "num"),
                          (t.tf, "num"), "<span class='tag l'>可調度</span>" if it["可調度"] else "<span class='tag h'>要徑</span>"],
                         "" if it["可調度"] else "crit")
        lv = ""
        if "leveled" in r:
            L = r["leveled"]
            mv = "、".join(f"{E(m['作業'].id)} 延後 {m['延後']} 天（{'在浮時內' if m['在浮時內'] else '超出浮時'}）" for m in L["moved"])
            lv = (f'<p><b>資源平衡建議</b>：{mv or "不需移動"}；平衡後總工期 {L["total"]} 工作日'
                  f'（{"不影響總工期" if L["total"] == total else "延長 " + str(L["total"] - total) + " 天"}）。</p>')
            for i, n in enumerate(r["names"]):
                if r["caps"].get(n) is not None and any(v > r["caps"][n] for v in r["profile"][n]):
                    lv += bars_svg(L["profile"][n], r["caps"].get(n), PALETTE[i % len(PALETTE)], label=f"{n}（平衡後）")
        out.append(
            "<h2>共用資源與可調度工項</h2>"
            f'<div class="panel">{charts}<div class="legend"><span><i style="background:#c8553d"></i>超過可用數量</span><span>虛線：可用數量</span></div></div>'
            + (f'<div class="panel" style="margin-top:12px"><table>{_th(["資源", "衝突期間", "#需求峰值", "#可用", "使用工項（粗體為可調度）"])}{crow}</table>{lv}</div>'
               if crow else '<p class="note">各資源每日需求都在可用數量內，沒有衝突。</p>')
            + f'<details class="panel" style="margin-top:12px"><summary>各資源使用工項（有浮時者可在 ES–LS 之間調度）</summary><table>'
              f'{_th(["資源", "ID", "作業", "#數量", "#ES", "#LS", "#TF", "調度"])}{items}</table></details>')
        if r["conflicts"]:
            cards.append(f'<div class="card"><b>{len(r["conflicts"])}</b><span>處資源衝突（{E("、".join(sorted({c["資源"] for c in r["conflicts"]})))}）</span></div>')
    c = adv.get("cost")
    if c:
        best, sh = c.get("best"), c["shortest"]
        rows = "".join(_tr([i, (s["工期"], "num"), E(s["趕工"]), (_num(s["直接成本"]), "num"), (_num(s["間接成本"]), "num"),
                            (_num(s["總成本"]), "num"), E("；".join(" → ".join(p) for p in s["要徑"]))],
                           "crit" if best and s is best else "") for i, s in enumerate(c["steps"]))
        slopes = "".join(_tr([E(t.id), E(t.name), (t.duration, "num"), (_num(t.cost), "num"), (t.crash_dur, "num"),
                              (_num(t.crash_cost), "num"), (f"{t.slope:g}", "num"),
                              (best["crashed"].get(t.id, 0) if best else "—", "num"), (sh["crashed"].get(t.id, 0), "num")])
                         for t in sorted((t for t in c.get("tasks", tasks) if t.slope is not None), key=lambda t: t.slope))
        def box(title, s, note):
            return (f'<div class="card"><span>{title}</span><b>{s["工期"]} 天</b><span>直接 {_num(s["直接成本"])}'
                    + (f'・總成本 {_num(s["總成本"])}' if s.get("總成本") is not None else "") + f'</span>'
                    f'<p class="note" style="color:#2b2522">要徑：{E("；".join(" → ".join(p) for p in s["要徑"]))}</p><p class="note">{note}</p></div>')
        boxes = box("正常工期", c["normal"], "全部作業採正常工期與正常成本")
        boxes += box("最低總成本工期", best, f"直接成本＋每日間接成本 {c['indirect']:g}×工期 最小") if best else \
            '<div class="card"><span>最低總成本工期</span><b>待確認</b><span>未提供每日間接成本</span></div>'
        boxes += box("最短工期", sh, f"依成本斜率由低至高逐日趕工到無法再縮短；若全部作業都趕工也只到 {c['all_crash_total']} 天，"
                                       f"但直接成本會達 {_num(c['all_crash_direct'])}")
        out.append(
            "<h2>成本與工期：最低成本要徑、最短工期要徑</h2>"
            f'<div class="cards">{boxes}</div>'
            f'<div class="panel" style="margin-top:12px">{curve_svg(c["steps"]) if best else ""}'
            f'<table>{_th(["步驟", "#總工期", "本步趕工（縮短 1 天）", "#直接成本", "#間接成本", "#總成本", "要徑"])}{rows}</table>'
            '<p class="note">每一步在「所有要徑」上找總成本斜率最低的作業組合各縮短 1 天（一條要徑至少壓縮一項）；'
            '若因搭接關係壓縮後總工期沒有縮短，改試下一組合。紅色列為最低總成本點。'
            + ('成本資料對應正常工期，故本節一律以單時估計工期計算。' if c.get("basis_single") else '') + '</p></div>'
            f'<details class="panel" style="margin-top:12px"><summary>作業成本斜率</summary><table>'
            f'{_th(["ID", "作業", "#正常工期", "#正常成本", "#趕工工期", "#趕工成本", "#斜率/天", "#最低成本方案縮短", "#最短工期方案縮短"])}{slopes}</table></details>')
        if best:
            cards.append(f'<div class="card"><b>{best["工期"]}／{sh["工期"]}</b><span>最低成本工期／最短工期（天）</span></div>')
    p = adv.get("pert")
    if p:
        mc = adv.get("mc")
        rows = "".join(_tr([E(x["作業"].id), E(x["作業"].name), (f"{x['a']:g}", "num"), (f"{x['m']:g}", "num"), (f"{x['b']:g}", "num"),
                            (f"{x['te']:.2f}", "num"), (f"{x['sigma']:.2f}", "num"), (f"{x['var']:.2f}", "num")],
                           "crit" if x["on_path"] else "") for x in p["rows"])
        tgt = p.get("target")
        stat = [("期望總工期 TE", f"{p['TE']:.1f} 天"), ("要徑標準差 σ", f"{p['sigma']:.2f} 天"),
                ("P80／P90（常態）", f"{p['quantiles'][80]:.1f}／{p['quantiles'][90]:.1f} 天")]
        if "p_target" in p:
            stat.append((f"{tgt} 天內完工機率", f"{p['p_target'] * 100:.1f}%"))
        sc = "".join(f'<div class="card"><span>{k}</span><b style="font-size:22px">{v}</b></div>' for k, v in stat)
        mch = ""
        if mc:
            lo, hi = int(mc["min"]), int(mc["max"]) + 1
            hist = [0] * (hi - lo + 1)
            for x in mc["totals"]:
                hist[int(x) - lo] += 1
            marks = {f"P50 {mc['quantiles'][50]:.1f}": (mc["quantiles"][50], "#2b2522"),
                     f"P90 {mc['quantiles'][90]:.1f}": (mc["quantiles"][90], "#c8553d")}
            if tgt:
                marks[f"合約 {tgt}"] = (tgt, "#2a7f8f")
            q = mc["quantiles"]
            crit = "".join(_tr([E(t.id), E(t.name), (f"{v * 100:.0f}%", "num")]) for t, v in mc["criticality"] if v > 0.001)
            mch = (f'<h3 style="font-size:15px;margin:16px 0 6px">蒙地卡羅模擬（{mc["runs"]} 次，Beta-PERT 抽樣）</h3>'
                   + bars_svg(hist, None, "#7b8fa6", h=150, label="總工期分佈（次數）", marks=marks, x0=lo)
                   + f'<p>平均 {mc["mean"]:.1f} 天；P10 {q[10]:.1f}、P50 {q[50]:.1f}、P80 {q[80]:.1f}、P90 {q[90]:.1f}、P95 {q[95]:.1f} 天'
                   + (f'；<b>{tgt} 天內完工機率 {mc["p_target"] * 100:.1f}%</b>' if "p_target" in mc else "") + "。</p>"
                   + f'<table>{_th(["ID", "作業", "#要徑指標（落在要徑上的比例）"])}{crit}</table>')
            cards.append(f'<div class="card"><b>{q[80]:.0f}</b><span>P80 工期（蒙地卡羅）</span></div>')
        out.append(
            f"<h2>工期估計：{E(meta.get('method_zh', ''))}</h2>"
            f'<div class="cards">{sc}</div><div class="panel" style="margin-top:12px">'
            f'<table>{_th(["ID", "作業", "#樂觀 a", "#最可能 m", "#悲觀 b", "#te=(a+4m+b)/6", "#σ=(b−a)/6", "#σ²"])}{rows}</table>'
            f'<p class="note">紅色列為 PERT 要徑（以不進位的 te 計算）。完工機率以中央極限定理近似：Z=(T−TE)/σ。'
            f'排程表中的工期採 te 無條件進位的整數天。</p>{mch}</div>')
    return "".join(cards), "".join(out), aoa_html
