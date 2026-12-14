"""主（母）計畫與次（子）計畫：拆分與合併。

拆分：依「子計畫」欄（未填則依「工項類別」）把主計畫拆成多個子計畫檔。
  子計畫中引用其他子計畫的先行作業，會以「介面作業」帶入：
  ID 寫成「子計畫代碼.作業ID」，工期與主計畫相同、最早開始日＝主計畫排定的開始日，
  備註標示「介面作業（由主計畫提供，唯讀）」，因此子計畫可獨立排程且日期與主計畫一致。
合併：讀入多個子計畫檔，刪除介面作業，把「代碼.ID」的跨計畫引用接回對應作業；
  若各子計畫的作業ID 沒有重複就保留原 ID，有重複則一律加上「代碼.」前綴。
"""
from __future__ import annotations

import re
from pathlib import Path

from core import _get, _norm, read_rows, split_pred

HEADERS = ["作業ID", "子計畫", "WBS編碼", "工項類別", "作業名稱", "作業描述", "單位", "工程量", "班組日產能",
           "班組數量", "工期", "先行作業", "最早開始日", "目標日期", "資源", "直接成本", "趕工工期", "趕工成本",
           "樂觀工期", "最可能工期", "悲觀工期", "作業要求", "資料來源", "備註"]
KEYS = {"作業ID": "id", "子計畫": "sub", "WBS編碼": "wbs", "工項類別": "package", "作業名稱": "name",
        "作業描述": "desc", "單位": "unit", "工程量": "qty", "班組日產能": "rate", "班組數量": "crews",
        "工期": "duration", "先行作業": "preds", "最早開始日": "snet", "目標日期": "target", "資源": "res",
        "直接成本": "cost", "趕工工期": "crash_dur", "趕工成本": "crash_cost", "樂觀工期": "opt",
        "最可能工期": "likely", "悲觀工期": "pess", "作業要求": "requirement", "資料來源": "source", "備註": "note"}
IFACE = "介面作業（由主計畫提供，唯讀）"


def _rows(path):
    out = []
    for r in read_rows(path):
        d = {h: _get(r, KEYS[h]) for h in HEADERS}
        d = {k: ("" if v is None else v) for k, v in d.items()}
        if isinstance(d["作業ID"], float) and d["作業ID"].is_integer():
            d["作業ID"] = int(d["作業ID"])
        d["作業ID"] = _norm(d["作業ID"])
        if d["作業ID"]:
            out.append(d)
    return out


def _split_preds(text):
    s = _norm(text)
    if s in ("", "—", "-", "無"):
        return []
    return [p.strip() for p in re.split(r"[,，、;；]+", s) if p.strip()]


def _ref(part, ids=None):
    """（作業ID, 關係字串）；提供 ids 時優先比對已知作業ID（支援含「-」「.」的ID）。"""
    return split_pred(part, ids)


def _code(text):
    c = re.sub(r"[\s.:：+\-]", "", _norm(text))
    return c or "未分類"


def _write(path, rows, caps_rows=None, title=None):
    import openpyxl
    from openpyxl.styles import Font, PatternFill

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "作業清單"
    ws.append(HEADERS)
    for r in rows:
        ws.append([r.get(h, "") for h in HEADERS])
    for c in ws[1]:
        c.font, c.fill = Font(bold=True), PatternFill("solid", fgColor="FBEDE7")
    for r in range(2, ws.max_row + 1):
        if _norm(ws.cell(r, HEADERS.index("備註") + 1).value).startswith(("介面作業", "介面任務")):
            for c in range(1, len(HEADERS) + 1):
                ws.cell(r, c).fill = PatternFill("solid", fgColor="EEF2F5")
    ws.freeze_panes = "B2"
    if caps_rows:
        w2 = wb.create_sheet("資源")
        w2.append(["資源名稱", "可用數量", "備註"])
        for r in caps_rows:
            w2.append(r)
    wb.save(path)


def _caps_rows(path):
    import openpyxl

    if Path(path).suffix.lower() not in (".xlsx", ".xlsm"):
        return []
    wb = openpyxl.load_workbook(path, data_only=True)
    if "資源" not in wb.sheetnames:
        return []
    return [list(r[:3]) for r in list(wb["資源"].iter_rows(values_only=True))[1:] if r and r[0]]


def split(master_path, tasks, cal, outdir: Path):
    """tasks 為已完成 CPM 的主計畫作業（提供介面作業的日期）。"""
    rows = _rows(master_path)
    by_row = {r["作業ID"]: r for r in rows}
    sched = {t.id: t for t in tasks}
    group = {}
    for r in rows:
        group[r["作業ID"]] = _code(r["子計畫"] or r["工項類別"] or "主計畫")
    caps = _caps_rows(master_path)
    outdir.mkdir(parents=True, exist_ok=True)
    summary = []
    for code in dict.fromkeys(group.values()):
        local = [dict(r) for r in rows if group[r["作業ID"]] == code]
        iface = {}
        for r in local:
            r["子計畫"] = code
            new = []
            for part in _split_preds(r["先行作業"]):
                pid, rest = _ref(part, group)
                if pid in group and group[pid] != code:
                    xid = f"{group[pid]}.{pid}"
                    iface[pid] = xid
                    new.append(xid + rest)
                else:
                    new.append(part)
            r["先行作業"] = ", ".join(new)
        extra = []
        for pid, xid in iface.items():
            src, t = by_row[pid], sched[pid]
            extra.append({"作業ID": xid, "子計畫": group[pid], "工項類別": src["工項類別"],
                          "作業名稱": f"【介面】{src['作業名稱']}", "工期": t.duration,
                          "最早開始日": cal.start_date(t).isoformat() if t.duration else cal.day(t.es).isoformat(),
                          "資料來源": f"主計畫 {pid}", "備註": IFACE})
        f = outdir / f"子計畫_{code}.xlsx"
        _write(f, extra + local, caps)
        mine = [sched[r["作業ID"]] for r in local]
        summary.append({"子計畫": code, "作業數": len(mine), "介面作業": len(extra),
                        "開始": cal.start_date(min(mine, key=lambda x: x.es)),
                        "完成": cal.finish_date(max(mine, key=lambda x: x.ef)),
                        "工期": max(t.ef for t in mine) - min(t.es for t in mine),
                        "含要徑作業": any(t.critical for t in mine), "檔案": f})
    return summary


def merge(paths, out_path: Path):
    plans = []
    for p in paths:
        rows = _rows(p)
        codes = {_norm(r["子計畫"]) for r in rows if not _norm(r["備註"]).startswith(("介面作業", "介面任務")) and _norm(r["子計畫"])}
        code = _code(codes.pop()) if len(codes) == 1 else _code(Path(p).stem.replace("子計畫_", ""))
        plans.append((code, rows, p))
    own = {}
    for code, rows, _ in plans:
        for r in rows:
            if not _norm(r["備註"]).startswith(("介面作業", "介面任務")):
                own.setdefault(r["作業ID"], []).append(code)
    clash = any(len(v) > 1 for v in own.values())
    newid = lambda code, tid: f"{code}.{tid}" if clash else tid
    known = {newid(c, tid) for tid, cs in own.items() for c in cs}
    codes = {c for c, _, _ in plans}
    merged, caps, issues = [], {}, []
    for code, rows, p in plans:
        for c in _caps_rows(p):
            name, qty = _norm(c[0]), c[1]
            if name in caps and caps[name][1] != qty:
                vals = [v for v in (caps[name][1], qty) if v not in (None, "")]
                issues.append(f"資源「{name}」在各子計畫的可用數量不同（{caps[name][1]} vs {qty}），"
                              + ("採較小值" if len(vals) == 2 else "採有填寫的值"))
                qty = min(vals) if vals else None
            caps[name] = [name, qty, c[2] if len(c) > 2 else ""]
        ids_here = {r["作業ID"] for r in rows}
        own_here = {r["作業ID"] for r in rows if not _norm(r["備註"]).startswith(("介面作業", "介面任務"))}
        for r in rows:
            if _norm(r["備註"]).startswith(("介面作業", "介面任務")):
                continue
            r = dict(r)
            r["子計畫"] = code
            r["作業ID"] = newid(code, r["作業ID"])
            new = []
            for part in _split_preds(r["先行作業"]):
                pid, rest = _ref(part, ids_here)
                c2, _, t2 = pid.partition(".")
                if pid not in own_here and t2 and c2 in codes:  # 介面作業「子計畫代碼.作業ID」
                    ref = newid(c2, t2)
                else:  # 本子計畫的作業（ID 本身可含「.」，例 1.2）
                    ref = newid(code, pid)
                if ref not in known:
                    issues.append(f"{r['作業ID']} 的先行作業 {pid} 在合併後找不到對應作業")
                new.append(ref + rest)
            r["先行作業"] = ", ".join(new)
            merged.append(r)
    _write(out_path, merged, list(caps.values()))
    return {"plans": [c for c, _, _ in plans], "tasks": len(merged), "prefixed": clash, "issues": issues}
