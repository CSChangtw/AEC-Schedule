"""工程進度規劃助理：核心計算模組。

負責：讀取作業表、解析從屬關係、計算工期、CPM（ES/EF/LS/LF/TF/FF）、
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
    "id": ["作業ID", "ID", "編號", "作業編號", "任務ID", "任務編號"],
    "name": ["作業名稱", "施工作業", "名稱", "任務名稱", "施工任務"],
    "wbs": ["WBS編碼", "WBS", "作業編碼", "任務編碼"],
    "package": ["工項類別", "分項", "工項類別名稱", "工作包", "工作包名稱"],
    "desc": ["作業描述", "任務描述", "工作內容", "描述"],
    "unit": ["單位"],
    "qty": ["工程量", "數量"],
    "rate": ["班組日產能", "日產能", "產能"],
    "crews": ["班組數量", "班組數", "班組"],
    "duration": ["工期", "工期(工作天)", "工期（工作天）", "工作天"],
    "preds": ["先行作業", "前置作業", "緊前作業", "緊前任務", "前置任務"],
    "requirement": ["作業要求", "任務要求", "品質要求", "驗收要求"],
    "source": ["資料來源", "來源", "依據"],
    "note": ["備註", "說明"],
    # 進階欄位（皆為選填）
    "sub": ["子計畫", "次計畫", "分計畫"],
    "res": ["資源", "使用資源", "共用資源", "機具"],
    "cost": ["直接成本", "正常成本", "成本"],
    "crash_dur": ["趕工工期", "最短工期", "壓縮工期"],
    "crash_cost": ["趕工成本", "趕工直接成本"],
    "opt": ["樂觀工期", "樂觀時間", "a"],
    "likely": ["最可能工期", "最可能時間", "m"],
    "pess": ["悲觀工期", "悲觀時間", "b"],
    "target": ["目標日期", "里程碑目標日", "契約節點日", "目標完成日"],
    "snet": ["最早開始日", "限制開始日", "不早於"],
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
            s += " " + self.type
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
    # 進階欄位
    sub: str = ""
    resources: dict = field(default_factory=dict)
    cost: float | None = None
    crash_dur: int | None = None
    crash_cost: float | None = None
    opt: float | None = None
    likely: float | None = None
    pess: float | None = None
    te: float | None = None
    sigma: float | None = None
    target: object = None   # dt.date
    snet: object = None     # dt.date
    interface: bool = False

    @property
    def critical(self) -> bool:
        return self.tf <= 1e-9

    @property
    def slope(self):
        """趕工成本斜率（每縮短一天增加的直接成本）。"""
        if (self.cost is None or self.crash_cost is None or self.crash_dur is None
                or self.duration is None or self.duration <= self.crash_dur):
            return None
        return (self.crash_cost - self.cost) / (self.duration - self.crash_dur)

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
        m = re.match(r"^([+\-]?[0-9]+(?:\.[0-9]+)?)", s)
        return float(m.group(1)) if m else None


def _pct_text(cell):
    v = cell.value
    if isinstance(v, (int, float)) and not isinstance(v, bool) and "%" in (cell.number_format or ""):
        return f"{v * 100:g}%"
    return v


def read_rows(path: str | Path, sheet: str = "作業清單") -> list[dict]:
    path = Path(path)
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        import openpyxl

        wb = openpyxl.load_workbook(path, data_only=True)
        legacy = {"作業清單": "任務清單"}.get(sheet)  # 舊版範本的工作表名稱
        ws = (wb[sheet] if sheet in wb.sheetnames else wb[legacy] if legacy in wb.sheetnames
              else wb.worksheets[0])
        # Excel 以百分比格式顯示的數值（50% 存成 0.5）轉成「50%」文字，保留「有 % 才是百分比」的資訊
        rows = [tuple(_pct_text(c) for c in r) for r in ws.iter_rows()]
        # 找標題列：含「作業ID」或「ID」的第一列
        hdr_idx = next(
            (i for i, r in enumerate(rows) if any(_norm(c) in COLUMNS["id"] for c in r)), None
        )
        if hdr_idx is None:
            raise ScheduleError("找不到標題列（需有「作業ID」欄）")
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


_REST_RE = re.compile(r"^\s*[:：]?\s*(?P<type>FS|SS|FF|SF)?\s*(?P<lag>[+\-]\s*\d+)?\s*(天|d|D|日)?$", re.I)


def split_pred(part: str, ids=None) -> tuple[str, str]:
    """把「C SS+6」拆成（作業ID, 關係字串）。

    提供 ids（所有作業ID）時，優先比對已知ID（取最長者），
    因此含「-」或「.」的ID（例 A-01、1.2）不會被誤判成搭接天數。
    """
    if ids:
        hits = [i for i in ids if part.startswith(i) and _REST_RE.match(part[len(i):])]
        if hits:
            i = max(hits, key=len)
            return i, part[len(i):]
    m = _PRED_RE.match(part)
    if not m:
        raise ScheduleError(f"無法解析先行作業「{part}」（格式例：B、C,D、B SS+2、C FF-1）")
    return m.group("id"), part[len(m.group("id")):]


def parse_preds(text, ids=None) -> list[Link]:
    s = _norm(text)
    if s in ("", "-", "—", "無", "－", "/"):
        return []
    links = []
    for part in re.split(r"[,，、;；]+", s):
        part = part.strip()
        if not part:
            continue
        pid, rest = split_pred(part, ids)
        m = _REST_RE.match(rest)
        if not m:
            raise ScheduleError(f"無法解析先行作業「{part}」（格式例：B、C,D、B SS+2、C FF-1）")
        links.append(Link(pred=pid, type=(m.group("type") or "FS").upper(),
                          lag=int(re.sub(r"\s", "", m.group("lag"))) if m.group("lag") else 0))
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
            raise ScheduleError(f"作業ID 重複：{tid}")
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
            requirement=_norm(_get(row, "requirement")),
            source=_norm(_get(row, "source")),
            note=_norm(_get(row, "note")),
            sub=_norm(_get(row, "sub")),
            resources=parse_resources(_get(row, "res")),
            cost=_num(_get(row, "cost")),
            crash_cost=_num(_get(row, "crash_cost")),
            opt=_num(_get(row, "opt")),
            likely=_num(_get(row, "likely")),
            pess=_num(_get(row, "pess")),
            target=_date_or_none(_get(row, "target")),
            snet=_date_or_none(_get(row, "snet")),
        )
        cd = _num(_get(row, "crash_dur"))
        t.crash_dur = int(math.ceil(cd - 1e-9)) if cd is not None else None
        t.interface = t.note.startswith(("介面作業", "介面任務"))
        raw_dur = _get(row, "duration")
        t._dur_input = _num(raw_dur)  # type: ignore[attr-defined]
        t._dur_pending = _norm(raw_dur) == PENDING  # type: ignore[attr-defined]
        for k in ("qty", "rate", "crews"):
            raw = _norm(_get(row, k))
            if raw == PENDING:
                t.pending.append({"qty": "工程量", "rate": "班組日產能", "crews": "班組數量"}[k])
        t._raw_preds = _get(row, "preds")  # type: ignore[attr-defined]
        tasks.append(t)
    if not tasks:
        raise ScheduleError("作業表沒有任何作業")
    for t in tasks:  # 讀完全部作業後再解析，才能辨識含「-」「.」的作業ID
        raw = t._raw_preds  # type: ignore[attr-defined]
        if isinstance(raw, float) and raw.is_integer():
            raw = int(raw)  # Excel 數字格式的單一先行作業（例 3.0）
        t.preds = parse_preds(raw, seen)
    return tasks


_RES_RE = re.compile(r"^(?P<name>.+?)\s*(?:[×xX*＊:：]\s*(?P<n>\d+(?:\.\d+)?))?$")


def parse_resources(text) -> dict:
    """「履帶吊車×2, 全套管機×2」→ {"履帶吊車": 2, "全套管機": 2}；未寫數量視為 1。"""
    out = {}
    for part in re.split(r"[,，、;；]+", _norm(text)):
        part = part.strip()
        if not part or part in ("—", "-", "無"):
            continue
        m = _RES_RE.match(part)
        out[m.group("name").strip()] = float(m.group("n")) if m.group("n") else 1.0
    return out


def _date_or_none(v):
    if v is None or _norm(v) in ("", "—", "-", PENDING):
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    try:
        return parse_date(_norm(v).split(" ")[0])
    except Exception:
        raise ScheduleError(f"日期格式錯誤：{v}（請用 YYYY-MM-DD）")


def load_capacities(path) -> dict:
    """讀取「資源」工作表：資源名稱、可用數量。數量空白者視為待確認（None）。"""
    path = Path(path)
    if path.suffix.lower() not in (".xlsx", ".xlsm"):
        return {}
    import openpyxl

    wb = openpyxl.load_workbook(path, data_only=True)
    if "資源" not in wb.sheetnames:
        return {}
    rows = list(wb["資源"].iter_rows(values_only=True))
    if not rows:
        return {}
    hdr = [_norm(c) for c in rows[0]]
    try:
        ni, ci = hdr.index("資源名稱"), hdr.index("可用數量")
    except ValueError:
        raise ScheduleError("「資源」工作表需有「資源名稱」與「可用數量」欄")
    return {_norm(r[ni]): _num(r[ci]) for r in rows[1:] if r and _norm(r[ni])}


def snet_index(cal, d) -> int:
    """日期 d 當日（含）以後的第一個工作日，換算成 0 起算的工作日序號。"""
    return cal.index_of(d - dt.timedelta(days=1))


# ---------------------------------------------------------------- 工期

def compute_durations(tasks: list[Task], method: str = "single") -> list[dict]:
    """工期 = 工程量 ÷（班組日產能 × 班組數量），無條件進位到整工作日。

    method：single 單時估計（預設）；pert／mc 三時估計：te = (a + 4m + b) ÷ 6，
    有三時資料的作業改用 te（無條件進位排程），σ = (b − a) ÷ 6。
    回傳待確認清單。直接填寫的「工期」優先，但若同時有工程量資料，
    會比對差異並提示。
    """
    issues = []
    for t in tasks:
        neg = [n for n, v in (("工程量", t.qty), ("班組日產能", t.rate), ("班組數量", t.crews),
                              ("工期", getattr(t, "_dur_input", None))) if v is not None and v < 0]
        if neg:
            t.duration, t.duration_basis = None, PENDING
            t.pending = sorted(set(t.pending + neg))
            issues.append({"作業ID": t.id, "作業名稱": t.name, "欄位": "、".join(neg),
                           "問題": "數值不可為負，請更正", "等級": PENDING})
            continue
        three = None not in (t.opt, t.likely, t.pess)
        if three:
            if not (t.opt <= t.likely <= t.pess):
                issues.append({"作業ID": t.id, "作業名稱": t.name, "欄位": "三時估計",
                               "問題": f"需符合 樂觀 ≤ 最可能 ≤ 悲觀（目前 {_fmt(t.opt)}／{_fmt(t.likely)}／{_fmt(t.pess)}）",
                               "等級": PENDING})
                three = False
            else:
                t.te = (t.opt + 4 * t.likely + t.pess) / 6
                t.sigma = (t.pess - t.opt) / 6
        if method in ("pert", "mc") and three:
            t.raw_duration = t.te
            t.duration = int(math.ceil(t.te - 1e-9))
            t.duration_basis = (f"三時估計 ({_fmt(t.opt)}+4×{_fmt(t.likely)}+{_fmt(t.pess)})÷6"
                                f" = {t.te:.2f} → {t.duration} 天，σ = {t.sigma:.2f}")
            if not t.source:
                issues.append({"作業ID": t.id, "作業名稱": t.name, "欄位": "資料來源",
                               "問題": "未註明三時估計的依據，無法追溯", "等級": "複核"})
            continue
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
                    {"作業ID": t.id, "作業名稱": t.name, "欄位": "工期",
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
                {"作業ID": t.id, "作業名稱": t.name, "欄位": "、".join(missing + ["工期"]),
                 "問題": "缺少計算依據，無法得出工期；請補工程量/產能/班組或直接提供工期",
                 "等級": PENDING}
            )
        if not t.source:
            issues.append(
                {"作業ID": t.id, "作業名稱": t.name, "欄位": "資料來源",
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
                raise ScheduleError(f"作業 {t.id} 的先行作業 {l.pred} 不存在")
            if l.pred == t.id:
                raise ScheduleError(f"作業 {t.id} 不能以自己為先行作業")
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
        raise ScheduleError("從屬關係形成循環（閉環錯誤），涉及作業：" + "、".join(loop))
    return out


def logic_checks(tasks: list[Task]) -> list[dict]:
    """檢查邏輯閉環以外的常見問題：開放端、孤立作業。"""
    issues = []
    has_succ = {l.pred for t in tasks for l in t.preds}
    starts = [t for t in tasks if not t.preds]
    ends = [t for t in tasks if t.id not in has_succ]
    if len(starts) > 1:
        issues.append({"作業ID": "、".join(t.id for t in starts), "作業名稱": "", "欄位": "先行作業",
                       "問題": f"有 {len(starts)} 個作業沒有先行作業（多個起點），請確認是否遺漏邏輯",
                       "等級": "複核"})
    if len(ends) > 1:
        issues.append({"作業ID": "、".join(t.id for t in ends), "作業名稱": "", "欄位": "後續作業",
                       "問題": f"有 {len(ends)} 個作業沒有後續作業（多個終點），建議接到竣工/移交里程碑",
                       "等級": "複核"})
    return issues


# ---------------------------------------------------------------- CPM

def cpm(tasks: list[Task], finish_override: int | None = None) -> int:
    """要徑法。支援 FS/SS/FF/SF 與正負搭接（lag）。

    時間軸以 0 起算：作業佔用工作日 es … ef-1。回傳總工期（工作日）。
    """
    for t in tasks:
        if t.duration is None:
            raise ScheduleError(f"作業 {t.id} 工期為「待確認」，無法排程")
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
        # 自由浮時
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


def parallel_groups(tasks: list[Task]) -> list[list[Task]]:
    """平行作業：最早開始（ES）與最早完成（EF）都相同，即同時開始、同時結束的兩項以上作業。
    工期 0 的里程碑不列入。"""
    groups: dict[tuple[int, int], list[Task]] = {}
    for t in tasks:
        if t.duration:
            groups.setdefault((t.es, t.ef), []).append(t)
    return [g for _, g in sorted(groups.items()) if len(g) > 1]


def parallel_map(tasks: list[Task]) -> dict[str, list[str]]:
    """作業ID → 與其平行的其他作業ID。"""
    out: dict[str, list[str]] = {}
    for g in parallel_groups(tasks):
        for t in g:
            out[t.id] = [x.id for x in g if x is not t]
    return out


def critical_path(tasks: list[Task]) -> list[Task]:
    return sorted([t for t in tasks if t.critical], key=lambda t: (t.es, t.ef))


def critical_chains(tasks: list[Task]) -> list[list[str]]:
    """列出所有由起點到終點、全由要徑作業與『緊』關係組成的路線。"""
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
            tight = (  # 容差比較：PERT 以小數工期計算時避免浮點誤差
                (l.type == "FS" and abs(t.es - (p.ef + l.lag)) < 1e-6)
                or (l.type == "SS" and abs(t.es - (p.es + l.lag)) < 1e-6)
                or (l.type == "FF" and abs(t.ef - (p.ef + l.lag)) < 1e-6)
                or (l.type == "SF" and abs(t.ef - (p.es + l.lag)) < 1e-6)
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
    chains = [c for c in chains if abs(by_id[c[-1]].ef - total) < 1e-6] or chains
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
