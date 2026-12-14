"""進階分析：里程碑、共用資源、成本工期（最低成本／最短工期）、工期估計（PERT／蒙地卡羅）。"""
from __future__ import annotations

import copy
import itertools
import math
import random

from core import PENDING, Task, cpm, critical_chains, topo_order

EPS = 1e-9


def _tight(t: Task, p: Task, l) -> bool:
    return ((l.type == "FS" and abs(t.es - (p.ef + l.lag)) < EPS)
            or (l.type == "SS" and abs(t.es - (p.es + l.lag)) < EPS)
            or (l.type == "FF" and abs(t.ef - (p.ef + l.lag)) < EPS)
            or (l.type == "SF" and abs(t.ef - (p.es + l.lag)) < EPS))


# ================================================================ 里程碑

def driving_path(tasks: list[Task], tid: str) -> list[str]:
    """由某作業往回追溯「控制其時間」的先行作業鏈（里程碑要徑）。"""
    by = {t.id: t for t in tasks}
    path = [tid]
    cur = by[tid]
    while True:
        cands = [(by[l.pred], l) for l in cur.preds if _tight(cur, by[l.pred], l)]
        if not cands:
            break
        # 取最晚完成者（同分取工期較長者）
        p, _ = max(cands, key=lambda c: (c[0].ef, c[0].duration or 0))
        path.append(p.id)
        cur = p
    return list(reversed(path))


def milestones(tasks: list[Task], cal) -> list[dict]:
    """工期 0 的作業，以及有「目標日期」的作業，都列入里程碑分析。"""
    rows = []
    for t in sorted(tasks, key=lambda x: x.ef):
        if not (t.milestone or t.target):
            continue
        at = t.ef
        date = cal.finish_date(t)
        row = {"作業ID": t.id, "里程碑": t.name, "累計工期": at, "預計日期": date,
               "目標日期": t.target, "目標工作日": None, "餘裕": None, "狀態": "—",
               "要徑": driving_path(tasks, t.id), "總浮時": t.tf}
        if t.target:
            tgt = cal.index_of(t.target)  # 目標日（含）當天結束時的已過工作日數
            row["目標工作日"] = tgt
            row["餘裕"] = tgt - at
            row["狀態"] = "符合" if tgt >= at else f"落後 {at - tgt} 天"
        rows.append(row)
    return rows


# ================================================================ 共用資源

def resource_profile(tasks: list[Task], total: int, start_key="es") -> dict:
    """每項資源每日用量。"""
    prof: dict[str, list[float]] = {}
    for t in tasks:
        if not t.duration:
            continue
        s = getattr(t, start_key)
        for r, q in t.resources.items():
            arr = prof.setdefault(r, [0.0] * max(total, 1))
            for d in range(int(s), int(s + t.duration)):
                if 0 <= d < len(arr):
                    arr[d] += q
    return prof


def level(tasks: list[Task], caps: dict) -> tuple[list[Task], int]:
    """序列式排程（SGS）資源平衡：依 LS 優先，在不超過可用量下盡早開始。"""
    work = copy.deepcopy(tasks)
    by = {t.id: t for t in work}
    order = topo_order(work)
    pos = {t.id: i for i, t in enumerate(order)}
    done: set[str] = set()
    use: dict[str, dict[int, float]] = {}
    remaining = list(order)
    while remaining:
        eligible = [t for t in remaining if all(l.pred in done for l in t.preds)]
        t = min(eligible, key=lambda x: (x.ls, x.es, pos[x.id]))
        d = t.duration or 0
        es = t.min_es
        for l in t.preds:
            p = by[l.pred]
            es = max(es, {"FS": p.ef + l.lag, "SS": p.es + l.lag, "FF": p.ef + l.lag - d,
                          "SF": p.es + l.lag - d}[l.type])
        es = max(0, es)
        need = {r: q for r, q in t.resources.items() if caps.get(r)}
        s = es
        while d and need and any(use.get(r, {}).get(day, 0) + q > caps[r] + EPS
                                  for r, q in need.items() for day in range(s, s + d)):
            s += 1
            if s > es + 2000:
                break
        t.es, t.ef = s, s + d
        for r, q in need.items():
            for day in range(s, s + d):
                use.setdefault(r, {})[day] = use.setdefault(r, {}).get(day, 0) + q
        done.add(t.id)
        remaining.remove(t)
    return work, max(t.ef for t in work)


def resources(tasks: list[Task], total: int, caps: dict) -> dict:
    names = sorted({r for t in tasks for r in t.resources})
    if not names:
        return {}
    prof = resource_profile(tasks, total)
    out = {"names": names, "caps": caps, "profile": prof, "conflicts": [], "items": [], "issues": []}
    for r in names:
        cap = caps.get(r)
        if cap is None:
            out["issues"].append({"作業ID": "—", "作業名稱": r, "欄位": "資源可用數量",
                                  "問題": f"資源「{r}」未提供可用數量，無法檢查衝突", "等級": PENDING})
            continue
        days = [d for d, v in enumerate(prof[r]) if v > cap + EPS]
        if days:
            # 連續區段
            seg = [[days[0], days[0]]]
            for d in days[1:]:
                if d == seg[-1][1] + 1:
                    seg[-1][1] = d
                else:
                    seg.append([d, d])
            for a, b in seg:
                users = [t for t in tasks if r in t.resources and t.duration and t.es <= b and t.ef > a]
                out["conflicts"].append({"資源": r, "起": a + 1, "迄": b + 1, "需求峰值": max(prof[r][a:b + 1]),
                                         "可用": cap, "工項": users})
    for t in tasks:
        for r, q in t.resources.items():
            out["items"].append({"資源": r, "作業": t, "數量": q, "可調度": t.tf > EPS,
                                 "調度範圍": (t.es, t.ls)})
    # 單一作業的需求就超過可用數量：無法靠調整時間解決，不做資源平衡
    infeasible = [(t, r, q) for t in tasks for r, q in t.resources.items()
                  if caps.get(r) is not None and q > caps[r] + EPS]
    for t, r, q in infeasible:
        out["issues"].append({"作業ID": t.id, "作業名稱": t.name, "欄位": "資源",
                              "問題": f"單一作業需要「{r}」{q:g}，超過可用數量 {caps[r]:g}，調整時間也無法解決；請增加可用數量或修改作業需求",
                              "等級": "複核"})
    if out["conflicts"] and not infeasible and all(caps.get(r) for r in names):
        lv, ltotal = level(tasks, caps)
        moved = []
        by = {t.id: t for t in tasks}
        for t in lv:
            sh = t.es - by[t.id].es
            if sh:
                moved.append({"作業": by[t.id], "延後": sh, "在浮時內": sh <= by[t.id].tf})
        out["leveled"] = {"tasks": lv, "total": ltotal, "moved": moved,
                          "profile": resource_profile(lv, max(ltotal, total))}
    return out


# ================================================================ 成本工期

def _paths(tasks: list[Task], limit=300) -> list[list[str]]:
    by = {t.id: t for t in tasks}
    nxt = {t.id: [] for t in tasks}
    for t in tasks:
        if not t.critical:
            continue
        for l in t.preds:
            p = by[l.pred]
            if p.critical and _tight(t, p, l) and t.id not in nxt[p.id]:
                nxt[p.id].append(t.id)
    has_pred = {x for v in nxt.values() for x in v}
    total = max(t.ef for t in tasks)
    starts = [t.id for t in tasks if t.critical and t.id not in has_pred]
    out = []

    def walk(n, path):
        if len(out) >= limit:
            return
        if not nxt[n]:
            if abs(by[n].ef - total) < EPS:
                out.append(path)
            return
        for m in nxt[n]:
            walk(m, path + [m])

    for s in starts:
        walk(s, [s])
    return out


def crash(tasks: list[Task], indirect: float | None):
    """逐日趕工：每次在所有要徑上以最低成本組合各縮短 1 天，直到無法再縮短。

    回傳每一步的工期、直接成本、間接成本、總成本、該步趕工的工項。
    若某組合縮短後總工期未減少（搭接關係造成），則改試下一組合。
    """
    work = copy.deepcopy(tasks)
    for t in work:
        t.min_dur = t.crash_dur if t.slope is not None else t.duration
        t._slope = t.slope
    total = cpm(work)
    direct = sum(t.cost or 0 for t in work)
    crashed: dict[str, int] = {}
    steps = [{"工期": total, "直接成本": direct, "趕工": "—", "要徑": critical_chains(work),
              "crashed": dict(crashed)}]
    for _ in range(500):
        paths = _paths(work)
        cand = [t for t in work if t.critical and t._slope is not None and t.duration > t.min_dur]
        cand.sort(key=lambda t: t._slope)
        cand = cand[:14]
        sets = []
        for k in (1, 2, 3):
            for combo in itertools.combinations(cand, k):
                ids = {c.id for c in combo}
                if all(any(x in ids for x in p) for p in paths):
                    sets.append((sum(c._slope for c in combo), combo))
        sets.sort(key=lambda x: x[0])
        progressed = False
        for cost, combo in sets[:40]:
            for c in combo:
                c.duration -= 1
            nt = cpm(work)
            if nt < total:
                total = nt
                direct += cost
                for c in combo:
                    crashed[c.id] = crashed.get(c.id, 0) + 1
                steps.append({"工期": total, "直接成本": direct,
                              "趕工": "、".join(f"{c.id}(−1天, {c._slope:g}/天)" for c in combo),
                              "要徑": critical_chains(work), "crashed": dict(crashed)})
                progressed = True
                break
            for c in combo:
                c.duration += 1
            cpm(work)
        if not progressed:
            break
    for s in steps:
        s["間接成本"] = None if indirect is None else indirect * s["工期"]
        s["總成本"] = None if indirect is None else s["直接成本"] + s["間接成本"]
    # 理論最短工期：全部作業採趕工工期
    allc = copy.deepcopy(tasks)
    for t in allc:
        if t.slope is not None:
            t.duration = t.crash_dur
    t_all = cpm(allc)
    best = min(steps, key=lambda s: (s["總成本"], s["工期"])) if indirect is not None else None
    return {"steps": steps, "normal": steps[0], "shortest": steps[-1], "best": best,
            "all_crash_total": t_all, "all_crash_paths": critical_chains(allc),
            "all_crash_direct": sum((t.crash_cost if t.slope is not None else (t.cost or 0)) for t in tasks)}


# ================================================================ 工期估計

def _phi(z):
    return 0.5 * (1 + math.erf(z / math.sqrt(2)))


def _z_for(p):
    lo, hi = -6.0, 6.0
    for _ in range(80):
        mid = (lo + hi) / 2
        if _phi(mid) < p:
            lo = mid
        else:
            hi = mid
    return (lo + hi) / 2


def pert(tasks: list[Task], target: float | None) -> dict:
    """以 te（不進位）計算要徑，σ² 為要徑上各作業變異數之和。"""
    work = copy.deepcopy(tasks)
    for t in work:
        if t.te is not None:
            t.duration = t.te
    TE = cpm(work)
    chains = critical_chains(work)
    by = {t.id: t for t in work}
    best = max(chains, key=lambda c: sum((by[x].sigma or 0) ** 2 for x in c)) if chains else []
    var = sum((by[x].sigma or 0) ** 2 for x in best)
    sd = math.sqrt(var)
    out = {"TE": TE, "sigma": sd, "path": best, "rows": [], "target": target}
    for t in work:
        if t.te is not None:
            out["rows"].append({"作業": t, "a": t.opt, "m": t.likely, "b": t.pess, "te": t.te,
                                "sigma": t.sigma, "var": t.sigma ** 2, "on_path": t.id in best})
    if target is not None:
        out["p_target"] = _phi((target - TE) / sd) if sd > 0 else (1.0 if target >= TE else 0.0)
    out["quantiles"] = {p: TE + _z_for(p / 100) * sd for p in (50, 80, 90, 95)}
    return out


def montecarlo(tasks: list[Task], target: float | None, runs=2000, seed=42) -> dict:
    """蒙地卡羅模擬：三時作業依 Beta-PERT 分佈抽樣，其餘為確定值。"""
    order = topo_order(tasks)
    idx = {t.id: i for i, t in enumerate(order)}
    n = len(order)
    preds = [[(idx[l.pred], l.type, l.lag) for l in t.preds] for t in order]
    succs = [[] for _ in range(n)]
    for j, ps in enumerate(preds):
        for i, ty, lag in ps:
            succs[i].append((j, ty, lag))
    mins = [t.min_es for t in order]
    rng = random.Random(seed)
    dist = []
    for t in order:
        if t.te is not None and t.pess > t.opt:
            a, m, b = t.opt, t.likely, t.pess
            al = 1 + 4 * (m - a) / (b - a)
            be = 1 + 4 * (b - m) / (b - a)
            dist.append((a, b, al, be))
        else:
            dist.append(None)
    base = [float(t.duration or 0) for t in order]
    totals, crit_count = [], [0] * n
    for _ in range(runs):
        d = [base[i] if dist[i] is None else dist[i][0] + (dist[i][1] - dist[i][0]) * rng.betavariate(dist[i][2], dist[i][3])
             for i in range(n)]
        es = [0.0] * n
        ef = [0.0] * n
        for j in range(n):
            e = mins[j]
            for i, ty, lag in preds[j]:
                e = max(e, ef[i] + lag if ty == "FS" else es[i] + lag if ty == "SS"
                        else ef[i] + lag - d[j] if ty == "FF" else es[i] + lag - d[j])
            es[j], ef[j] = e, e + d[j]
        T = max(ef)
        lf = [T] * n
        ls = [0.0] * n
        for j in range(n - 1, -1, -1):
            v = T
            for k, ty, lag in succs[j]:
                v = min(v, ls[k] - lag if ty == "FS" else ls[k] - lag + d[j] if ty == "SS"
                        else lf[k] - lag if ty == "FF" else lf[k] - lag + d[j])
            lf[j], ls[j] = v, v - d[j]
            if ls[j] - es[j] <= 1e-6:
                crit_count[j] += 1
        totals.append(T)
    totals.sort()
    q = lambda p: totals[min(len(totals) - 1, int(p / 100 * len(totals)))]
    out = {"runs": runs, "totals": totals, "mean": sum(totals) / runs,
           "quantiles": {p: q(p) for p in (10, 50, 80, 90, 95)},
           "min": totals[0], "max": totals[-1],
           "criticality": sorted(((order[i], crit_count[i] / runs) for i in range(n)), key=lambda x: -x[1])}
    if target is not None:
        out["p_target"] = sum(1 for x in totals if x <= target + EPS) / runs
    return out
