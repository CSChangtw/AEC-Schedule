"""工程進度規劃助理：核心計算模組。

負責：讀取任務表、解析緊前關係、計算工期、CPM（ES/EF/LS/LF/TF/FF）、
工作日曆換算。所有缺漏資料一律標記「待確認」，不自行補造。
"""
from __future__ import annotations

import csv
import datetime as dt
import math
import re
from dataclasses import dataclass, field
from pathlib import Path

PENDING = "待確認"
REL_TYPES = ("FS", "SS", "FF", "SF")
REL_ZH = {"FS": "完成-開始", "SS": "開始-開始", "FF": "完成-完成", "SF": "開始-完成"}

# 輸入欄位（繁中標題）與可接受的別名
COLUMNS = {
    "id": ["任務ID", "ID", "編號", "任務編號"],
    "name": ["任務名稱", "施工任務", "名稱"],
    "wbs": ["WBS編碼", "WBS", "任務編碼"],
    "package": ["工作包", "分項", "工作包名稱"],
    "desc": ["任務描述", "工作內容", "描述"],
    "unit": ["單位"],
    "qty": ["工程量", "數量"],
    "rate": ["班組日產能", "日產能", "產能"],
    "crews": ["班組數量", "班組數", "班組"],
    "duration": ["工期", "工期(工作天)", "工期（工作天）", "工作天"],
    "preds": ["緊前任務", "前置任務", "緊前作業"],
    "requirement": ["任務要求", "品質要求", "驗收要求"],
    "source": ["資料來源", "來源", "依據"],
    "note": ["備註", "說明"],
}


class ScheduleError(Exception):
    pass


@dataclass
class Link:
    pred: str
    type: str = "FS"
    lag: int = 0

    def label(self) -> str:
        s = self.pred
        if self.type != "FS" or self.lag:
            s += self.type
        if self.lag:
            s += f"{self.lag:+d}"
        return s


@dataclass
class Task:
    id: str
    name: str
    wbs: str = ""
    package: str = ""
    desc: str = ""
    unit: str = ""
    qty: float | None = None
    rate: float | None = None
    crews: float | None = None
    duration: int | None = None
    raw_duration: float | None = None
    duration_basis: str = ""
    preds: list[Link] = field(default_factory=list)
    requirement: str = ""
    source: str = ""
    note: str = ""
    pending: list[str] = field(default_factory=list)
    # CPM 結果（以 0 為起點的連續工作日時間軸）
    es: int = 0
    ef: int = 0
    ls: int = 0
    lf: int = 0
    tf: int = 0
    ff: int = 0
    # 追蹤用：強制時間
    min_es: int = 0
    fixed: tuple[int, int] | None = None

    @property
    def critical(self) -> bool:
        return self.tf <= 0

    @property
    def milestone(self) -> bool:
        return (self.duration or 0) == 0


# ---------------------------------------------------------------- 讀檔

def _norm(s) -> str:
    if s is None:
        return ""
    return str(s).strip().replace("　", " ")


def _num(v):
    """轉數字；空白或『待確認』回傳 None。"""
    s = _norm(v).replace(",", "").replace("，", "")
    if s in ("", "-", "—", "－", PENDING, "?", "？"):
        return None
    try:
        return float(s)
    except ValueError:
        m = re.match(r"^([0-9.]+)", s)
        return float(m.group(1)) if m else None


def read_rows(path: str | Path, sheet: str = "任務清單") -> list[dict]:
    path = Path(path)
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        import openpyxl

        wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb[sheet] if sheet in wb.sheetnames else wb.worksheets[0]
        rows = list(ws.iter_rows(values_only=True))
        # 找標題列：含「任務ID」或「ID」的第一列
        hdr_idx = next(
            (i for i, r in enumerate(rows) if any(_norm(c) in COLUMNS["id"] for c in r)), None
        )
        if hdr_idx is None:
            raise ScheduleError("找不到標題列（需有「任務ID」欄）")
        hdr = [_norm(c) for c in rows[hdr_idx]]
        out = []
        for r in rows[hdr_idx + 1 :]:
            if not any(_norm(c) for c in r):
                continue
            out.append({hdr[i]: r[i] for i in range(min(len(hdr), len(r))) if hdr[i]})
        return out
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def _get(row: dict, key: str):
    for alias in COLUMNS[key]:
        if alias in row:
            return row[alias]
    return None


_PRED_RE = re.compile(
    r"^(?P<id>[^\s:：+\-]+?)\s*[:：]?\s*(?P<type>FS|SS|FF|SF)?\s*"
    r"(?P<lag>[+\-]\s*\d+)?\s*(天|d|D|日)?$",
    re.I,
)


def parse_preds(text) -> list[Link]:
    s = _norm(text)
    if s in ("", "-", "—", "無", "－", "/"):
        return []
    links = []
    for part in re.split(r"[,，、;；]+", s):
        part = part.strip()
        if not part:
            continue
        m = _PRED_RE.match(part)
        if not m:
            raise ScheduleError(f"無法解析緊前任務「{part}」（格式例：B、C,D、B SS+2、C FF-1）")
        links.append(
            Link(
                pred=m.group("id"),
                type=(m.group("type") or "FS").upper(),
                lag=int(re.sub(r"\s", "", m.group("lag"))) if m.group("lag") else 0,
            )
        )
    return links


def load_tasks(path) -> list[Task]:
    tasks = []
    seen = set()
    for row in read_rows(path):
        tid = _norm(_get(row, "id"))
        if not tid:
            continue
        if tid.endswith(".0"):
            tid = tid[:-2]
        if tid in seen:
            raise ScheduleError(f"任務ID 重複：{tid}")
        seen.add(tid)
        t = Task(
            id=tid,
            name=_norm(_get(row, "name")) or tid,
            wbs=_norm(_get(row, "wbs")),
            package=_norm(_get(row, "package")),
            desc=_norm(_get(row, "desc")),
            unit=_norm(_get(row, "unit")),
            qty=_num(_get(row, "qty")),
            rate=_num(_get(row, "rate")),
            crews=_num(_get(row, "crews")),
            preds=parse_preds(_get(row, "preds")),
            requirement=_norm(_get(row, "requirement")),
            source=_norm(_get(row, "source")),
            note=_norm(_get(row, "note")),
        )
        raw_dur = _get(row, "duration")
        t._dur_input = _num(raw_dur)  # type: ignore[attr-defined]
        t._dur_pending = _norm(raw_dur) == PENDING  # type: ignore[attr-defined]
        for k in ("qty", "rate", "crews"):
            raw = _norm(_get(row, k))
            if raw == PENDING:
                t.pending.append({"qty": "工程量", "rate": "班組日產能", "crews": "班組數量"}[k])
        tasks.append(t)
    if not tasks:
        raise ScheduleError("任務表沒有任何任務")
    return tasks


# ---------------------------------------------------------------- 工期

def compute_durations(tasks: list[Task]) -> list[dict]:
    """工期 = 工程量 ÷（班組日產能 × 班組數量），無條件進位到整工作日。

    回傳待確認清單。直接填寫的「工期」優先，但若同時有工程量資料，
    會比對差異並提示。
    """
    issues = []
    for t in tasks:
        given = getattr(t, "_dur_input", None)
        calc = None
        if t.qty is not None and t.rate and t.crews:
            calc = t.qty / (t.rate * t.crews)
        if given is not None:
            t.raw_duration = given
            t.duration = int(math.ceil(given - 1e-9))
            t.duration_basis = "直接填入工期"
            if calc is not None and math.ceil(calc - 1e-9) != t.duration:
                issues.append(
                    {"任務ID": t.id, "任務名稱": t.name, "欄位": "工期",
                     "問題": f"填入工期 {t.duration} 天與計算值 {calc:.2f} 天不一致，請複核",
                     "等級": "複核"}
                )
        elif calc is not None:
            t.raw_duration = calc
            t.duration = int(math.ceil(calc - 1e-9))
            t.duration_basis = (
                f"{_fmt(t.qty)}{t.unit} ÷ ({_fmt(t.rate)}{t.unit}/天 × {_fmt(t.crews)}班組)"
                f" = {calc:.2f} → {t.duration} 天"
            )
        else:
            missing = []
            if t.qty is None:
                missing.append("工程量")
            if not t.rate:
                missing.append("班組日產能")
            if not t.crews:
                missing.append("班組數量")
            t.pending = sorted(set(t.pending + missing + ["工期"]), key=lambda x: x)
            t.duration = None
            t.duration_basis = PENDING
            issues.append(
                {"任務ID": t.id, "任務名稱": t.name, "欄位": "、".join(missing + ["工期"]),
                 "問題": "缺少計算依據，無法得出工期；請補工程量/產能/班組或直接提供工期",
                 "等級": PENDING}
            )
        if not t.source:
            issues.append(
                {"任務ID": t.id, "任務名稱": t.name, "欄位": "資料來源",
                 "問題": "未註明資料來源（工程量清單/施工組織設計/班組統計…），無法追溯",
                 "等級": "複核"}
            )
    return issues


def _fmt(x) -> str:
    if x is None:
        return PENDING
    return str(int(x)) if float(x).is_integer() else f"{x:g}"


# ---------------------------------------------------------------- 邏輯檢查

def topo_order(tasks: list[Task]) -> list[Task]:
    by_id = {t.id: t for t in tasks}
    for t in tasks:
        for l in t.preds:
            if l.pred not in by_id:
                raise ScheduleError(f"任務 {t.id} 的緊前任務 {l.pred} 不存在")
            if l.pred == t.id:
                raise ScheduleError(f"任務 {t.id} 不能以自己為緊前任務")
    indeg = {t.id: len({l.pred for l in t.preds}) for t in tasks}
    succ: dict[str, list[str]] = {t.id: [] for t in tasks}
    for t in tasks:
        for p in {l.pred for l in t.preds}:
            succ[p].append(t.id)
    order_index = {t.id: i for i, t in enumerate(tasks)}
    ready = sorted([k for k, v in indeg.items() if v == 0], key=order_index.get)
    out = []
    while ready:
        k = ready.pop(0)
        out.append(by_id[k])
        for s in succ[k]:
            indeg[s] -= 1
            if indeg[s] == 0:
                ready.append(s)
                ready.sort(key=order_index.get)
    if len(out) != len(tasks):
        loop = [k for k, v in indeg.items() if v > 0]
        raise ScheduleError("邏輯關係形成循環（閉環錯誤），涉及任務：" + "、".join(loop))
    return out


def logic_checks(tasks: list[Task]) -> list[dict]:
    """檢查邏輯閉環以外的常見問題：開放端、孤立任務。"""
    issues = []
    has_succ = {l.pred for t in tasks for l in t.preds}
    starts = [t for t in tasks if not t.preds]
    ends = [t for t in tasks if t.id not in has_succ]
    if len(starts) > 1:
        issues.append({"任務ID": "、".join(t.id for t in starts), "任務名稱": "", "欄位": "緊前任務",
                       "問題": f"有 {len(starts)} 個任務沒有緊前任務（多個起點），請確認是否遺漏邏輯",
                       "等級": "複核"})
    if len(ends) > 1:
        issues.append({"任務ID": "、".join(t.id for t in ends), "任務名稱": "", "欄位": "緊後任務",
                       "問題": f"有 {len(ends)} 個任務沒有緊後任務（多個終點），建議接到竣工/移交里程碑",
                       "等級": "複核"})
    return issues


# ---------------------------------------------------------------- CPM

def cpm(tasks: list[Task], finish_override: int | None = None) -> int:
    """關鍵線路法。支援 FS/SS/FF/SF 與正負搭接（lag）。

    時間軸以 0 起算：任務佔用工作日 es … ef-1。回傳總工期（工作日）。
    """
    for t in tasks:
        if t.duration is None:
            raise ScheduleError(f"任務 {t.id} 工期為「待確認」，無法排程")
    order = topo_order(tasks)
    by_id = {t.id: t for t in tasks}

    for t in order:
        d = t.duration
        if t.fixed is not None:
            t.es, t.ef = t.fixed
            continue
        es = t.min_es
        for l in t.preds:
            p = by_id[l.pred]
            if l.type == "FS":
                es = max(es, p.ef + l.lag)
            elif l.type == "SS":
                es = max(es, p.es + l.lag)
            elif l.type == "FF":
                es = max(es, p.ef + l.lag - d)
            elif l.type == "SF":
                es = max(es, p.es + l.lag - d)
        t.es, t.ef = es, es + d

    total = max(t.ef for t in tasks)
    if finish_override is not None:
        total = max(total, finish_override)

    succs: dict[str, list[tuple[Task, Link]]] = {t.id: [] for t in tasks}
    for t in tasks:
        for l in t.preds:
            succs[l.pred].append((t, l))

    for t in reversed(order):
        d = t.duration
        lf = total
        for s, l in succs[t.id]:
            if l.type == "FS":
                lf = min(lf, s.ls - l.lag)
            elif l.type == "SS":
                lf = min(lf, s.ls - l.lag + d)
            elif l.type == "FF":
                lf = min(lf, s.lf - l.lag)
            elif l.type == "SF":
                lf = min(lf, s.lf - l.lag + d)
        t.lf, t.ls = lf, lf - d
        t.tf = t.ls - t.es
        # 自由時差
        ff = total - t.ef
        for s, l in succs[t.id]:
            if l.type == "FS":
                ff = min(ff, s.es - (t.ef + l.lag))
            elif l.type == "SS":
                ff = min(ff, s.es - (t.es + l.lag))
            elif l.type == "FF":
                ff = min(ff, s.ef - (t.ef + l.lag))
            elif l.type == "SF":
                ff = min(ff, s.ef - (t.es + l.lag))
        t.ff = max(0, ff)
    return total


def critical_path(tasks: list[Task]) -> list[Task]:
    return sorted([t for t in tasks if t.critical], key=lambda t: (t.es, t.ef))


def critical_chains(tasks: list[Task]) -> list[list[str]]:
    """列出所有由起點到終點、全由關鍵任務與『緊』關係組成的路線。"""
    by_id = {t.id: t for t in tasks}
    crit = {t.id for t in tasks if t.critical}
    succ: dict[str, list[str]] = {t.id: [] for t in tasks}
    for t in tasks:
        if t.id not in crit:
            continue
        for l in t.preds:
            p = by_id[l.pred]
            if l.pred not in crit:
                continue
            tight = (
                (l.type == "FS" and t.es == p.ef + l.lag)
                or (l.type == "SS" and t.es == p.es + l.lag)
                or (l.type == "FF" and t.ef == p.ef + l.lag)
                or (l.type == "SF" and t.ef == p.es + l.lag)
            )
            if tight and t.id not in succ[l.pred]:
                succ[l.pred].append(t.id)
    has_pred = {s for v in succ.values() for s in v}
    starts = [t.id for t in sorted(tasks, key=lambda x: x.es) if t.id in crit and t.id not in has_pred]
    chains: list[list[str]] = []

    def walk(node, path):
        if len(chains) > 20:
            return
        nxt = succ[node]
        if not nxt:
            chains.append(path)
            return
        for n in nxt:
            walk(n, path + [n])

    for s in starts:
        walk(s, [s])
    total = max(t.ef for t in tasks)
    chains = [c for c in chains if by_id[c[-1]].ef == total] or chains
    return chains


# ---------------------------------------------------------------- 日曆

class WorkCalendar:
    def __init__(self, start: dt.date, workdays: set[int], holidays: set[dt.date],
                 extra_workdays: set[dt.date] | None = None):
        self.start = start
        self.workdays = workdays
        self.holidays = holidays
        self.extra = extra_workdays or set()
        self._days: list[dt.date] = []

    def is_work(self, d: dt.date) -> bool:
        if d in self.extra:
            return True
        return d.isoweekday() in self.workdays and d not in self.holidays

    def day(self, idx: int) -> dt.date:
        """第 idx 個工作日（0 起算）的日期。"""
        d = self._days[-1] + dt.timedelta(days=1) if self._days else self.start
        while len(self._days) <= idx:
            if self.is_work(d):
                self._days.append(d)
            d += dt.timedelta(days=1)
            if len(self._days) == 0 and (d - self.start).days > 400:
                raise ScheduleError("日曆設定錯誤：找不到工作日")
        return self._days[idx]

    def index_of(self, d: dt.date) -> int:
        """回傳到 d（含）為止已經過的工作日數。"""
        n = 0
        while self.day(n) <= d:
            n += 1
        return n

    def start_date(self, t: Task) -> dt.date:
        return self.day(t.es) if t.duration else self.day(max(t.es - 1, 0))

    def finish_date(self, t: Task) -> dt.date:
        return self.day(max(t.ef - 1, 0))


def parse_workdays(s: str) -> set[int]:
    out = set()
    for part in s.replace("，", ",").split(","):
        part = part.strip()
        if "-" in part:
            a, b = part.split("-")
            out.update(range(int(a), int(b) + 1))
        elif part:
            out.add(int(part))
    if not out or not out <= set(range(1, 8)):
        raise ScheduleError("工作日格式錯誤，例：1-5（週一至週五）或 1-6")
    return out


def parse_dates(s: str | None) -> set[dt.date]:
    if not s:
        return set()
    p = Path(s)
    text = p.read_text(encoding="utf-8") if p.exists() else s
    out = set()
    for tok in re.split(r"[\s,，、;]+", text):
        tok = tok.strip()
        if re.match(r"^\d{4}[-/]\d{1,2}[-/]\d{1,2}$", tok):
            y, m, d = re.split(r"[-/]", tok)
            out.add(dt.date(int(y), int(m), int(d)))
    return out


def parse_date(s: str) -> dt.date:
    y, m, d = re.split(r"[-/]", s.strip())
    return dt.date(int(y), int(m), int(d))
