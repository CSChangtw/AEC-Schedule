"""進度追蹤、偏差分析、預警分級與糾偏方案比較。"""
from __future__ import annotations

import copy
import datetime as dt
import html
import json
import math
from pathlib import Path

from core import (Link, ScheduleError, Task, WorkCalendar, _date_or_none, _get, _norm,
                  _num, cpm, read_rows)
from exporters import CSS, gantt_svg


# ---------------------------------------------------------------- 基準計畫存取

def save_baseline(path: Path, tasks: list[Task], cal: WorkCalendar, total: int, meta: dict) -> None:
    data = {
        "meta": meta,
        "calendar": {"start": cal.start.isoformat(), "workdays": sorted(cal.workdays),
                     "holidays": sorted(d.isoformat() for d in cal.holidays),
                     "makeup": sorted(d.isoformat() for d in cal.extra)},
        "total": total,
        "tasks": [{
            "id": t.id, "name": t.name, "wbs": t.wbs, "package": t.package, "unit": t.unit,
            "qty": t.qty, "rate": t.rate, "crews": t.crews, "duration": t.duration,
            "preds": [[l.pred, l.type, l.lag] for l in t.preds],
            "es": t.es, "ef": t.ef, "ls": t.ls, "lf": t.lf, "tf": t.tf, "source": t.source,
            "min_es": t.min_es,  # 「最早開始日」限制，追蹤預測時仍須遵守
        } for t in tasks],
    }
    path.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")


def load_baseline(path: Path):
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    c = data["calendar"]
    cal = WorkCalendar(dt.date.fromisoformat(c["start"]), set(c["workdays"]),
                       {dt.date.fromisoformat(d) for d in c["holidays"]},
                       {dt.date.fromisoformat(d) for d in c.get("makeup", [])})
    tasks = []
    for d in data["tasks"]:
        t = Task(id=d["id"], name=d["name"], wbs=d["wbs"], package=d["package"], unit=d["unit"],
                 qty=d["qty"], rate=d["rate"], crews=d["crews"], duration=d["duration"],
                 preds=[Link(*p) for p in d["preds"]], source=d.get("source", ""))
        t.es, t.ef, t.ls, t.lf, t.tf = d["es"], d["ef"], d["ls"], d["lf"], d["tf"]
        t.min_es = d.get("min_es", 0)
        tasks.append(t)
    return tasks, cal, data["total"], data["meta"]


# ---------------------------------------------------------------- 實際進度

def load_progress(path, base: dict[str, Task], cal: WorkCalendar) -> dict[str, dict]:
    """欄位：作業ID、實際完成量 或 完成百分比、實際開始日（選填）、實際完成日（選填）。

    完成百分比必須標「%」（文字 50%，或 Excel 百分比格式）；沒標 % 的數字視為完成量。"""
    out = {}
    for row in read_rows(path, sheet="實際進度"):
        tid = _norm(_get(row, "id"))
        if tid.endswith(".0"):
            tid = tid[:-2]
        if not tid:
            continue
        if tid not in base:
            raise ScheduleError(f"實際進度表中的作業 {tid} 不在基準計畫內")
        t = base[tid]
        # 只有標「%」的值才視為百分比；沒標 % 的數字一律視為完成量，避免「1」被誤判成 100%
        done = pct = None
        for col in ("完成百分比", "實際完成量"):
            raw = _norm(row.get(col))
            v = _num(raw)
            if v is None:
                continue
            if "%" in raw or "％" in raw:
                if pct is None:
                    pct = v / 100
            elif col == "完成百分比":
                raise ScheduleError(
                    f"作業 {tid} 的完成百分比「{raw}」沒有標 %，無法判斷是百分比還是完成量；"
                    f"請寫成「{raw}%」，或改填在「實際完成量」欄")
            else:
                done = v
        if pct is None and done is not None:
            if not t.qty:
                raise ScheduleError(
                    f"作業 {tid} 沒有工程量，實際完成量「{_num_txt(done)}」無法換算；請改填完成百分比並標 %（例如 50%）")
            pct = done / t.qty
        if pct is None:
            continue  # 未回報，不推估
        a_start = _date_or_none(row.get("實際開始日"))  # 接受文字日期與 Excel 日期格式
        a_fin = _date_or_none(row.get("實際完成日"))
        out[tid] = {
            "pct": max(0.0, min(1.0, pct)),
            "done": done if done is not None else (pct * t.qty if t.qty else None),
            "start": a_start,
            "finish": a_fin,
            "note": _norm(row.get("備註")),
        }
    return out


def _num_txt(v):
    return f"{v:g}"


def planned_pct(t: Task, s: int) -> float:
    if not t.duration:
        return 1.0 if s >= t.es else 0.0
    return max(0.0, min(1.0, (s - t.es) / t.duration))


# ---------------------------------------------------------------- 預測

def forecast(base: list[Task], prog: dict, s: int, cal: WorkCalendar,
             overrides: dict[str, dict] | None = None):
    """以狀態日 s（已完成工作日數）重新排程剩餘工作。

    overrides：{作業ID: {"remaining": 天數} 或 {"overlap": 比例}}，用於糾偏情境。
    回傳 (tasks, total, 各作業剩餘工期)。
    """
    overrides = overrides or {}
    tasks = copy.deepcopy(base)
    remaining = {}
    for t in tasks:
        p = prog.get(t.id)
        pct = p["pct"] if p else 0.0
        if pct >= 1.0:
            fin = cal.index_of(p["finish"]) if p and p["finish"] else min(t.ef, s)
            st = cal.index_of(p["start"]) - 1 if p and p["start"] else min(t.es, fin)
            t.fixed = (st, fin)
            t.duration = fin - st
            t.done, t.label = True, "完成"
            remaining[t.id] = 0
            continue
        if pct > 0:
            a_start = cal.index_of(p["start"]) - 1 if p["start"] else min(t.es, s - 1)
            elapsed = max(1, s - a_start)
            rate = pct / elapsed  # 實際日進度
            rem = math.ceil((1 - pct) / rate - 1e-9)
            rem = overrides.get(t.id, {}).get("remaining", rem)
            remaining[t.id] = rem
            # 進行中作業：從狀態日接續剩餘工期；已開工故不再受 FS/SS 約束，
            # 但 FF/SF（完成約束）仍有效
            t.preds = [l for l in t.preds if l.type in ("FF", "SF")]
            t.min_es = s
            t.real_start = a_start
            t.duration = rem
            t.disp_es, t.label = a_start, f"剩{rem}天"
        else:
            remaining[t.id] = t.duration
            t.min_es = max(t.min_es, s)  # 未開工作業不能早於狀態日，也不能早於原「最早開始日」
    # 以進行中作業的「實際開始」為基準的 SS/SF 關係，換算成後續作業的最早時間
    by_id = {t.id: t for t in tasks}
    for t in tasks:
        keep = []
        for l in t.preds:
            p = by_id[l.pred]
            rs = getattr(p, "real_start", None)
            if rs is not None and l.type in ("SS", "SF") and t.fixed is None:
                t.min_es = max(t.min_es, rs + l.lag - (t.duration if l.type == "SF" else 0))
            else:
                keep.append(l)
        t.preds = keep
    # 工序搭接情境：把指定作業的 FS 後續改成 SS（剩餘工期 × 比例）＋ FF
    for tid, ov in overrides.items():
        if "overlap" in ov:
            src = next(x for x in tasks if x.id == tid)
            lag = math.ceil(src.duration * ov["overlap"])
            for t in tasks:
                new = []
                for l in t.preds:
                    if l.pred == tid and l.type == "FS":
                        new += [Link(tid, "SS", l.lag + lag), Link(tid, "FF", l.lag + 1 if t.duration else l.lag)]
                    else:
                        new.append(l)
                t.preds = new
    total = cpm(tasks)
    return tasks, total, remaining


# ---------------------------------------------------------------- 分析主流程

def analyze(base: list[Task], cal: WorkCalendar, total0: int, prog: dict, status: dt.date,
            warn: float, alert: float):
    s = cal.index_of(status)
    fc_tasks, total1, remaining = forecast(base, prog, s, cal)
    fc = {t.id: t for t in fc_tasks}
    rows = []
    for t in base:
        p = prog.get(t.id)
        plan = planned_pct(t, s)
        act = p["pct"] if p else None
        dev = (act - plan) if act is not None else None
        f = fc[t.id]
        slip = f.ef - t.ef  # 完成日延後天數
        affects_total = total1 > total0 and f.tf <= 0 and slip > 0
        if act is None and plan > 0:
            level, why = "中", "應已開工但未回報實際進度"
        elif dev is None and slip > t.tf:
            level, why = "中", f"受前序延誤影響，預計延後 {slip} 天開工／完工（TF={t.tf}）"
        elif dev is None and slip > 0:
            level, why = "低", f"受前序影響延後 {slip} 天，仍在總浮時內"
        elif dev is None:
            level, why = "—", "尚未到計畫開工時間"
        elif affects_total or (dev * 100 <= -alert and t.tf == 0):
            level, why = "高", "要徑作業延誤，影響總工期" if affects_total else f"要徑作業偏差超過 {alert:g} 個百分點"
        elif dev * 100 <= -warn or slip > 0:
            if slip > t.tf:
                level, why = "中", f"預計延後 {slip} 天，超出總浮時（TF={t.tf}）"
            elif slip > t.tf * 0.5 and t.tf > 0:
                level, why = "中", f"預計延後 {slip} 天，已消耗超過一半總浮時（TF={t.tf}）"
            elif dev * 100 <= -warn:
                level, why = "中", f"進度偏差 {dev * 100:.0f} 個百分點，可能造成後續工序延遲"
            else:
                level, why = "低", f"預計延後 {slip} 天，仍在總浮時 {t.tf} 天內"
        else:
            level, why = "低", "按計畫進行，無明顯風險"
        rows.append({
            "task": t, "planned": plan, "actual": act, "dev": dev, "fc": f, "slip": slip,
            "remaining": remaining.get(t.id), "level": level, "why": why,
        })
    return s, fc_tasks, total1, rows


def remedies(base, cal, prog, s, total0, total1, rows, max_crew_factor=2.0):
    """針對影響最大的延誤作業，比較三種糾偏方案。"""
    cands = [r for r in rows if r["level"] == "高" and r["actual"] is not None and r["actual"] < 1]
    cands = cands or [r for r in rows if r["level"] == "中" and r["actual"] is not None and 0 < r["actual"] < 1]
    if not cands:
        return None
    r = min(cands, key=lambda r: (r["fc"].tf, r["task"].es, r["dev"]))
    t, rem = r["task"], r["remaining"]
    target = max(1, t.ef - s)  # 回到基準完成日所需剩餘天數
    out = {"task": t, "remaining": rem, "target": target, "options": []}

    crews = t.crews or 1
    need = math.ceil(crews * rem / target - 1e-9)
    cap = max(crews + 1, math.floor(crews * max_crew_factor))
    use = min(need, cap)
    new_rem = math.ceil(rem * crews / use - 1e-9)
    _, tot, _ = forecast(base, prog, s, cal, {t.id: {"remaining": new_rem}})
    extra = "" if use == need else f"；完全追回需 {need} 組，超過作業面合理上限，取 {use} 組試算"
    out["options"].append({
        "方案": "增加作業班組", "調整措施": f"班組 {crews:g} → {use} 組（剩餘 {rem}→{new_rem} 天）{extra}",
        "資源投入": "增加人力與機具", "預計總工期": tot,
        "優缺點": "直接加快當前作業；增加成本，需確認作業面可容納" + ("" if t.crews else "（原班組數未提供，以 1 組估算，待確認）")})

    ot = math.ceil(rem / 1.25 - 1e-9)
    _, tot, _ = forecast(base, prog, s, cal, {t.id: {"remaining": ot}})
    out["options"].append({
        "方案": "延長作業時間", "調整措施": f"每日 8→10 小時（效率約 ×1.25，剩餘 {rem}→{ot} 天）",
        "資源投入": "加班費、照明與安全管理", "預計總工期": tot,
        "優缺點": "不需增派人力；長時間作業需注意疲勞與夜間安全，並符合勞動法規工時上限"})

    _, tot, _ = forecast(base, prog, s, cal, {t.id: {"overlap": 0.5}})
    has_fs = any(l.pred == t.id and l.type == "FS" for x in base for l in x.preds)
    if not has_fs:
        out["options"].append({
            "方案": "優化工序邏輯", "調整措施": "後續工序已採搭接（SS/FF），無 FS 關係可再壓縮；可檢討分區流水作業或搭接天數",
            "資源投入": "不增加資源", "預計總工期": tot,
            "優缺點": "需重新檢討作業分區與工藝間隔，由工程師評估後再修改作業表"})
        out["base_total"], out["fc_total"] = total0, total1
        return out
    out["options"].append({
        "方案": "優化工序邏輯", "調整措施": "後續工序改為搭接：本作業剩餘量完成 50% 即可分段開始（SS＋FF）",
        "資源投入": "不增加資源", "預計總工期": tot,
        "優缺點": "可壓縮要徑；需技術複核作業面、品質檢驗點與交叉施工安全"})
    out["base_total"], out["fc_total"] = total0, total1
    return out


# ---------------------------------------------------------------- 輸出

LEVEL_CLS = {"高": "h", "中": "m", "低": "l", "—": "p"}


def s_curve_svg(base: list[Task], prog: dict, s: int, total: int) -> str:
    weight = {t.id: max(t.duration or 0, 0) for t in base}
    W = sum(weight.values()) or 1
    pts = [(k, sum(weight[t.id] * planned_pct(t, k) for t in base) / W) for k in range(total + 1)]
    act = sum(weight[t.id] * (prog[t.id]["pct"] if t.id in prog else 0) for t in base) / W
    w, h, l, b = 640, 260, 48, 30
    X = lambda k: l + (w - l - 20) * k / max(total, 1)
    Y = lambda p: h - b - (h - b - 16) * p
    s_ = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}" font-size="11" '
          'font-family="Noto Sans TC,PingFang TC,Microsoft JhengHei,WenQuanYi Zen Hei,sans-serif">']
    for p in (0, .2, .4, .6, .8, 1):
        s_.append(f'<line x1="{l}" x2="{w - 20}" y1="{Y(p)}" y2="{Y(p)}" stroke="#f0e6e1"/>'
                  f'<text x="{l - 6}" y="{Y(p) + 4}" text-anchor="end" fill="#8a7f79">{int(p * 100)}%</text>')
    s_.append('<polyline fill="none" stroke="#7b8fa6" stroke-width="2.5" points="' +
              " ".join(f"{X(k):.1f},{Y(p):.1f}" for k, p in pts) + '"/>')
    plan_now = pts[min(s, total)][1]
    s_.append(f'<line x1="{X(0)}" y1="{Y(0)}" x2="{X(s)}" y2="{Y(act)}" stroke="#c8553d" stroke-width="2.5" stroke-dasharray="5 3"/>')
    s_.append(f'<circle cx="{X(s)}" cy="{Y(act)}" r="5" fill="#c8553d"/><circle cx="{X(s)}" cy="{Y(plan_now)}" r="5" fill="#7b8fa6"/>')
    s_.append(f'<text x="{X(s) + 8}" y="{Y(act) + 14}" fill="#c8553d" font-weight="700">實際 {act * 100:.0f}%</text>')
    s_.append(f'<text x="{X(s) + 8}" y="{Y(plan_now) - 6}" fill="#7b8fa6" font-weight="700">計畫 {plan_now * 100:.0f}%</text>')
    for k in range(0, total + 1, max(1, total // 8)):
        s_.append(f'<text x="{X(k)}" y="{h - 10}" text-anchor="middle" fill="#8a7f79">第{k}天</text>')
    s_.append("</svg>")
    return "".join(s_), plan_now, act


def write_tracking(outdir: Path, base, cal, total0, meta, prog, status, s, fc_tasks, total1, rows, rem):
    import openpyxl
    from openpyxl.styles import Font, PatternFill

    fills = {"高": "F9D6CF", "中": "FBEEC5", "低": "DCEFDC"}
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "偏差分析"
    hdr = ["作業ID", "施工作業", "基準工期", "計畫完成%", "實際完成%", "偏差(百分點)", "剩餘工期預測",
           "基準完成日", "預測完成日", "延後天數", "基準TF", "預警等級", "影響分析"]
    ws.append(hdr)
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="FBEDE7")
    for r in rows:
        t, f = r["task"], r["fc"]
        ws.append([t.id, t.name, t.duration, round(r["planned"] * 100, 1),
                   round(r["actual"] * 100, 1) if r["actual"] is not None else "未回報",
                   round(r["dev"] * 100, 1) if r["dev"] is not None else "—",
                   r["remaining"], cal.finish_date(t).isoformat(), cal.finish_date(f).isoformat(),
                   r["slip"], t.tf, r["level"], r["why"]])
        if r["level"] in fills:
            ws.cell(ws.max_row, 12).fill = PatternFill("solid", fgColor=fills[r["level"]])
    for col, wdt in zip("ABCDEFGHIJKLM", [8, 16, 9, 10, 10, 11, 12, 12, 12, 9, 8, 9, 40]):
        ws.column_dimensions[col].width = wdt
    ws2 = wb.create_sheet("糾偏方案")
    if rem:
        ws2.append([f"針對作業 {rem['task'].id} {rem['task'].name}：剩餘預測 {rem['remaining']} 天，回到基準完成日需在 {rem['target']} 天內完成"])
        ws2.append(["方案", "調整措施", "資源投入", "預計總工期", "優缺點"])
        for o in rem["options"]:
            ws2.append([o["方案"], o["調整措施"], o["資源投入"], o["預計總工期"], o["優缺點"]])
        for col, wdt in zip("ABCDE", [14, 44, 22, 11, 56]):
            ws2.column_dimensions[col].width = wdt
    else:
        ws2.append(["目前沒有需要糾偏的延誤作業"])
    wb.save(outdir / "進度偏差分析.xlsx")

    curve, plan_now, act_now = s_curve_svg(base, prog, s, max(total0, total1))
    trs = "".join(
        f"<tr><td>{html.escape(r['task'].id)}</td><td>{html.escape(r['task'].name)}</td>"
        f"<td class='num'>{r['planned'] * 100:.0f}%</td>"
        f"<td class='num'>{'未回報' if r['actual'] is None else f'{r_pct(r)}%'}</td>"
        f"<td class='num'>{dev_txt(r)}</td>"
        f"<td class='num'>{r['slip']:+d}</td>"
        f"<td><span class='tag {LEVEL_CLS[r['level']]}'>{r['level']}</span></td>"
        f"<td style='white-space:normal'>{html.escape(r['why'])}</td></tr>"
        for r in sorted(rows, key=lambda r: ("高中低—".index(r["level"]), r["task"].es)))
    if rem:
        opts = "".join(
            f"<tr><td><b>{o['方案']}</b></td><td style='white-space:normal'>{html.escape(o['調整措施'])}</td>"
            f"<td>{o['資源投入']}</td><td class='num'><b>{o['預計總工期']}</b> 天</td>"
            f"<td style='white-space:normal'>{html.escape(o['優缺點'])}</td></tr>" for o in rem["options"])
        rem_html = (f"<p>針對 <b>{html.escape(rem['task'].id)} {html.escape(rem['task'].name)}</b>："
                    f"依實際日進度推估剩餘 {rem['remaining']} 天；要回到基準完成日，需在 {rem['target']} 天內完成。</p>"
                    f"<table><tr><th>方案</th><th>調整措施</th><th>資源投入</th><th class='num'>預計總工期</th><th>優缺點</th></tr>{opts}</table>"
                    "<p class='note'>糾偏方案為試算結果，須結合現場資源、從屬關係與安全風險由工程師確認後才可更新計畫。</p>")
    else:
        rem_html = "<p>目前沒有需要糾偏的延誤作業。</p>"
    hi = sum(r["level"] == "高" for r in rows)
    md = sum(r["level"] == "中" for r in rows)
    actual_map = {k: v["pct"] for k, v in prog.items()}
    doc = f"""<!DOCTYPE html><html lang="zh-Hant"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{html.escape(meta.get('project', '施工進度計畫'))}｜進度預警</title><style>{CSS}</style></head><body><main>
<h1>{html.escape(meta.get('project', '施工進度計畫'))}<em>｜進度追蹤與預警</em></h1>
<p class="sub">狀態日 {status.isoformat()}（第 {s} 個工作日）・基準開工 {cal.start.isoformat()}</p>
<div class="cards">
<div class="card"><b>{act_now * 100:.0f}%</b><span>實際累計完成（計畫 {plan_now * 100:.0f}%）</span></div>
<div class="card"><b>{(act_now - plan_now) * 100:+.0f}</b><span>進度偏差（百分點）</span></div>
<div class="card"><b>{total0} → {total1}</b><span>總工期：基準 → 預測（工作日）</span></div>
<div class="card"><b>{cal.day(max(total1 - 1, 0)).isoformat()}</b><span>預測完工日（基準 {cal.day(max(total0 - 1, 0)).isoformat()}）</span></div>
<div class="card"><b>{hi} / {md}</b><span>高 / 中 預警作業數</span></div>
</div>
<h2>預警清單</h2><div class="panel"><table><tr><th>ID</th><th>作業</th><th class="num">計畫</th><th class="num">實際</th><th class="num">偏差</th><th class="num">完成日延後</th><th>等級</th><th>影響分析</th></tr>{trs}</table></div>
<h2>累計進度趨勢（依工期加權）</h2><div class="panel">{curve}
<div class="legend"><span><i style="background:#7b8fa6"></i>計畫進度</span><span><i style="background:#c8553d"></i>實際進度</span></div></div>
<h2>糾偏方案比較</h2><div class="panel">{rem_html}</div>
<h2>預測甘特圖</h2><div class="panel">{gantt_svg(fc_tasks, cal, total1, actual_map, s)}
<div class="legend"><span><i style="background:#c8553d"></i>預測要徑作業</span><span><i style="background:#7b8fa6"></i>非要徑作業</span><span><i style="background:#2e7d4f"></i>實際完成比例</span></div></div>
</main></body></html>"""
    (outdir / "進度預警報告.html").write_text(doc, encoding="utf-8")


def r_pct(r):
    return f"{r['actual'] * 100:.0f}"


def dev_txt(r):
    return "—" if r["dev"] is None else f"{r['dev'] * 100:+.0f}"
