"""箭線圖(AOA／ADM)。

由節點圖(AON)邏輯轉換：
- 每項作業一條實箭線（開始事件 → 完成事件），長度＝工期。
- 虛作業：作業時間為 0、以虛箭線表示，只表示從屬關係。FS 關係以虛作業連接；FS 有時距時以「時距箭線」表示。
- SS／FF／SF 搭接關係以標註類型與時距的虛線箭線表示；計算時一律換算成
  對後續作業「開始事件」的約束，事件時間與 AON 的 CPM 結果完全一致。
- 里程碑（工期 0）視為事件節點。
- 可合併的虛作業會自動合併，事件依拓撲順序編號（箭尾編號 < 箭頭編號）。
"""
from __future__ import annotations

import html
from dataclasses import dataclass

from core import Task, topo_order


@dataclass
class Arc:
    tail: str
    head: str
    length: float
    kind: str            # act 作業／dummy 虛作業／lag 時距／overlap 搭接
    task: str = ""       # 作業或搭接所屬作業
    label: str = ""
    display_tail: str = ""   # 繪圖用（搭接箭線的視覺起訖）
    display_head: str = ""


class AOA:
    def __init__(self, tasks: list[Task]):
        self.tasks = tasks
        self.by_id = {t.id: t for t in tasks}
        self.parent: dict[str, str] = {}
        self.arcs: list[Arc] = []
        self.ms_label: dict[str, str] = {}
        self._build()
        self._merge()
        self._number()
        self._times()

    # ---------- union-find
    def f(self, x):
        while self.parent.setdefault(x, x) != x:
            self.parent[x] = self.parent[self.parent[x]]
            x = self.parent[x]
        return x

    def union(self, a, b):
        ra, rb = self.f(a), self.f(b)
        if ra != rb:
            self.parent[rb] = ra

    # ---------- 建網
    def _build(self):
        S = lambda t: f"S:{t}"
        E = lambda t: f"E:{t}"
        self.f("START")
        self.f("END")
        has_succ = {l.pred for t in self.tasks for l in t.preds}
        for t in self.tasks:
            d = t.duration or 0
            if d == 0:
                self.union(S(t.id), E(t.id))
                self.ms_label[S(t.id)] = t.id
            else:
                self.arcs.append(Arc(S(t.id), E(t.id), d, "act", t.id, f"{t.id} {t.name}"))
            if not t.preds:
                self.arcs.append(Arc("START", S(t.id), 0, "dummy"))
            if t.min_es:
                self.arcs.append(Arc("START", S(t.id), t.min_es, "lag", t.id, f"限制開始 第{t.min_es + 1}天"))
            if t.id not in has_succ:
                self.arcs.append(Arc(E(t.id), "END", 0, "dummy"))
            for l in t.preds:
                p = self.by_id[l.pred]
                dp = p.duration or 0
                if l.type == "FS":
                    if l.lag >= 0:
                        self.arcs.append(Arc(E(p.id), S(t.id), l.lag, "dummy" if l.lag == 0 else "lag",
                                             t.id, "" if l.lag == 0 else f"FS+{l.lag}"))
                    else:
                        self.arcs.append(Arc(S(p.id), S(t.id), dp + l.lag, "overlap", t.id, f"FS{l.lag:+d}",
                                             E(p.id), S(t.id)))
                elif l.type == "SS":
                    self.arcs.append(Arc(S(p.id), S(t.id), l.lag, "overlap", t.id, f"SS{l.lag:+d}" if l.lag else "SS",
                                         S(p.id), S(t.id)))
                elif l.type == "FF":
                    self.arcs.append(Arc(S(p.id), S(t.id), dp + l.lag - d, "overlap", t.id,
                                         f"FF{l.lag:+d}" if l.lag else "FF", E(p.id), E(t.id)))
                else:  # SF
                    self.arcs.append(Arc(S(p.id), S(t.id), l.lag - d, "overlap", t.id,
                                         f"SF{l.lag:+d}" if l.lag else "SF", S(p.id), E(t.id)))

    def _merge(self):
        """合併可省略的虛作業：箭尾僅此一條外出或箭頭僅此一條進入，且不造成平行作業。"""
        changed = True
        while changed:
            changed = False
            for a in list(self.arcs):
                if a.kind != "dummy":
                    continue
                u, v = self.f(a.tail), self.f(a.head)
                if u == v:
                    self.arcs.remove(a)
                    changed = True
                    continue
                out_u = [x for x in self.arcs if self.f(x.tail) == u]
                in_v = [x for x in self.arcs if self.f(x.head) == v]
                if len(out_u) != 1 and len(in_v) != 1:
                    continue
                # 不可讓兩條作業箭線有相同箭尾與箭頭
                pairs = {}
                ok = True
                for x in self.arcs:
                    if x is a or x.kind != "act":
                        continue
                    t_, h_ = self.f(x.tail), self.f(x.head)
                    t_ = u if t_ == v else t_
                    h_ = u if h_ == v else h_
                    if t_ == h_ or (t_, h_) in pairs:
                        ok = False
                        break
                    pairs[(t_, h_)] = 1
                # 合併後不可出現作業與搭接箭線方向相反的迴圈（由 longest path 保護）
                if not ok:
                    continue
                self.parent[v] = u
                self.arcs.remove(a)
                changed = True
                break
        # 重複的虛作業只留一條
        seen = set()
        for a in list(self.arcs):
            key = (self.f(a.tail), self.f(a.head), a.kind, a.length, a.label)
            if a.kind in ("dummy",) and key in seen:
                self.arcs.remove(a)
            seen.add(key)

    def _number(self):
        nodes = {self.f(x) for a in self.arcs for x in (a.tail, a.head)}
        nodes |= {self.f("START"), self.f("END")}
        succ = {n: set() for n in nodes}
        indeg = {n: 0 for n in nodes}
        for a in self.arcs:
            u, v = self.f(a.tail), self.f(a.head)
            if v not in succ[u]:
                succ[u].add(v)
                indeg[v] += 1
        # 以 AON 的最早時間排序，讓編號順著時間
        est = {}
        for t in self.tasks:
            est[self.f(f"S:{t.id}")] = min(est.get(self.f(f"S:{t.id}"), 1e9), t.es)
            est[self.f(f"E:{t.id}")] = min(est.get(self.f(f"E:{t.id}"), 1e9), t.ef)
        est[self.f("START")] = -1
        est[self.f("END")] = 1e9
        ready = sorted([n for n in nodes if indeg[n] == 0], key=lambda n: est.get(n, 0))
        order = []
        while ready:
            n = ready.pop(0)
            order.append(n)
            for v in succ[n]:
                indeg[v] -= 1
                if indeg[v] == 0:
                    ready.append(v)
                    ready.sort(key=lambda x: est.get(x, 0))
        self.order = order
        self.no = {n: i + 1 for i, n in enumerate(order)}
        # 里程碑名稱掛到事件
        self.node_ms = {}
        for k, tid in self.ms_label.items():
            self.node_ms.setdefault(self.f(k), []).append(tid)

    def _times(self):
        et = {n: 0.0 for n in self.order}
        for n in self.order:
            for a in self.arcs:
                if self.f(a.tail) == n:
                    v = self.f(a.head)
                    et[v] = max(et[v], et[n] + a.length)
        total = et[self.f("END")]
        lt = {n: total for n in self.order}
        # FF／SF 的限制作用在作業完成事件上，箭線只用來顯示；以節點圖計算的 LS／LF 補回事件最遲時間
        for t in self.tasks:
            for key, v in ((f"S:{t.id}", t.ls), (f"E:{t.id}", t.lf)):
                if key in self.parent:
                    lt[self.f(key)] = min(lt[self.f(key)], v)
        for n in reversed(self.order):
            for a in self.arcs:
                if self.f(a.tail) == n:
                    lt[n] = min(lt[n], lt[self.f(a.head)] - a.length)
        self.et, self.lt, self.total = et, lt, total

    # ---------- 輸出
    def event_rows(self):
        rows = []
        for n in self.order:
            rows.append({"事件": self.no[n], "ET 最早時間": self.et[n], "LT 最遲時間": self.lt[n],
                         "事件浮時": self.lt[n] - self.et[n],
                         "說明": "開工" if n == self.f("START") else "完工" if n == self.f("END")
                         else "里程碑 " + "、".join(self.node_ms[n]) if n in self.node_ms else ""})
        return rows

    def arc_rows(self):
        kind = {"act": "作業", "dummy": "虛作業", "lag": "時距", "overlap": "搭接"}
        rows = []
        for a in sorted(self.arcs, key=lambda a: (self.no[self.f(a.tail)], self.no[self.f(a.head)])):
            t = self.by_id.get(a.task)
            i, j = self.no[self.f(a.tail)], self.no[self.f(a.head)]
            if a.kind == "overlap":
                i, j = self.no[self.f(a.display_tail)], self.no[self.f(a.display_head)]
            if a.kind == "act":
                tf = t.tf
            else:
                tf = self.lt[self.f(a.head)] - self.et[self.f(a.tail)] - a.length
            rows.append({"箭線": f"({i},{j})", "類型": kind[a.kind], "作業／關係": a.label or "—",
                         "時間": a.length, "總浮時": tf, "要徑": "是" if tf <= 1e-9 else ""})
        return rows

    def svg(self, cal=None) -> str:
        n_total = max(self.total, 1)
        left, right, top = 40, 60, 110
        width = max(900, min(2200, int(n_total * 14) + left + right))
        X = lambda t: left + (width - left - right) * t / n_total
        crit_node = {n: abs(self.lt[n] - self.et[n]) < 1e-9 for n in self.order}
        # 分配列（lane）：要徑事件優先放在中線
        lanes: dict[int, list[float]] = {}
        lane_of = {}
        segs: dict[int, list[tuple[float, float]]] = {}
        inc = {}
        for a in self.arcs:
            if a.kind == "act":
                inc.setdefault(self.f(a.head), []).append(self.f(a.tail))

        def ok(n, x, ln):
            if any(abs(x - x2) <= 56 for x2 in lanes.get(ln, [])):
                return None
            new = []
            for p in inc.get(n, []):
                if p not in lane_of:
                    continue
                xa = X(self.et[p]) + (0 if lane_of[p] == ln else 44)
                if lane_of[p] == ln and any(xa + 1 < x2 < x - 1 for x2 in lanes.get(ln, [])):
                    return None
                new.append((xa, x))
            for a0, b0 in new:
                if any(a0 < b1 - 1 and a1 < b0 - 1 for a1, b1 in segs.get(ln, [])):
                    return None
            # 已存在的線段不可穿過新節點
            if any(a1 + 1 < x < b1 - 1 for a1, b1 in segs.get(ln, [])):
                return None
            return new

        for n in sorted(self.order, key=lambda n: (not crit_node[n], self.et[n])):
            x = X(self.et[n])
            cands = [0, 1, -1, 2, -2, 3, -3, 4, -4, 5, -5] if crit_node[n] else [1, -1, 2, -2, 3, -3, 4, -4, 5, -5, 0]
            for ln in cands:
                new = ok(n, x, ln)
                if new is not None:
                    lanes.setdefault(ln, []).append(x)
                    segs.setdefault(ln, []).extend(new)
                    lane_of[n] = ln
                    break
            else:
                ln = max(lanes) + 1
                lanes[ln] = [x]
                lane_of[n] = ln
        lmin, lmax = min(lane_of.values()), max(lane_of.values())
        gap = 92
        height = top + (lmax - lmin + 1) * gap + 50
        Y = lambda n: top + 30 + (lane_of[n] - lmin) * gap
        R = 15
        out = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{width}" height="{height}" font-size="11" '
               'font-family="Noto Sans TC,PingFang TC,Microsoft JhengHei,WenQuanYi Zen Hei,sans-serif">'
               '<defs><marker id="aa" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto">'
               '<path d="M0 0L10 5L0 10z" fill="#9b8f88"/></marker>'
               '<marker id="ac" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto">'
               '<path d="M0 0L10 5L0 10z" fill="#c8553d"/></marker>'
               '<marker id="ao" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto">'
               '<path d="M0 0L10 5L0 10z" fill="#2a7f8f"/></marker></defs>']
        # 時間軸
        step = 5 if n_total <= 120 else 10
        t = 0
        while t <= n_total + 1e-9:
            x = X(t)
            out.append(f'<line x1="{x:.1f}" x2="{x:.1f}" y1="56" y2="{height - 20}" stroke="#f1e8e3"/>')
            out.append(f'<text x="{x:.1f}" y="50" text-anchor="middle" fill="#8a7f79" font-size="10">{int(t)}</text>')
            if cal is not None and t > 0:
                d = cal.day(int(t) - 1)
                out.append(f'<text x="{x:.1f}" y="36" text-anchor="middle" fill="#b0a59f" font-size="9">{d.month}/{d.day}</text>')
            t += step
        out.append(f'<text x="{left}" y="14" fill="#8a7f79" font-size="11">時間刻度：工作日（事件依最早時間 ET 定位）</text>')

        def path(u, v, bend=0, bow=False):
            x1, y1, x2, y2 = X(self.et[u]), Y(u), X(self.et[v]), Y(v)
            k = R * 0.72
            if abs(y1 - y2) < 1 and bow and x2 - x1 > 2 * R:
                h = 30 + min(30, (x2 - x1) / 12)
                mx = (x1 + x2) / 2
                return (f"M{x1 + k} {y1 - k} Q{mx} {y1 - 2 * h} {x2 - k - 2} {y2 - k - 2}", mx, y1 - h - 4, x2 - x1)
            if abs(y1 - y2) < 1:
                return f"M{x1 + R} {y1} L{x2 - R - 2} {y2}", (x1 + x2) / 2, y1 - 6, x2 - x1 - 2 * R
            if x2 - x1 < 2 * R + 14:  # 時間幾乎相同：彎曲
                cx = max(x1, x2) + 40 + bend
                return (f"M{x1 + k} {y1 + (k if y2 > y1 else -k)} C{cx} {y1} {cx} {y2} {x2 + R} {y2}",
                        cx - 10, (y1 + y2) / 2, 60)
            # 先轉到目標列再水平前進
            sy = 1 if y2 > y1 else -1
            tw = min(44, max(18, (x2 - x1 - R) / 2))
            return (f"M{x1 + k} {y1 + sy * k} C{x1 + tw * .6} {y1 + sy * 30} {x1 + tw * .4} {y2} {x1 + tw} {y2} L{x2 - R - 2} {y2}",
                    (x1 + tw + x2 - R) / 2, y2 - 6, x2 - x1 - tw - R)

        def fit(txt, room, px=11.5):
            n = max(1, int(room / px))
            return txt if len(txt) <= n else txt[:max(1, n - 1)] + "…"

        for a in sorted(self.arcs, key=lambda a: a.kind != "act"):
            if a.kind == "overlap":
                u, v = self.f(a.display_tail), self.f(a.display_head)
            else:
                u, v = self.f(a.tail), self.f(a.head)
            if u == v:
                continue
            t = self.by_id.get(a.task)
            if a.kind == "act":
                crit = t is not None and t.critical
                col = "#c8553d" if crit else "#6f7f8c"
                d, lx, ly, room = path(u, v)
                out.append(f'<path d="{d}" fill="none" stroke="{col}" stroke-width="{2.6 if crit else 1.6}" marker-end="url(#{"ac" if crit else "aa"})"/>')
                name = html.escape(fit(f"{t.id} {t.name}", room))
                out.append(f'<text x="{lx:.1f}" y="{ly:.1f}" text-anchor="middle" fill="{col}" font-weight="700">{name}</text>')
                out.append(f'<text x="{lx:.1f}" y="{ly + 17:.1f}" text-anchor="middle" fill="#8a7f79">{t.duration:g}天</text>')
                out[-2] = out[-2].replace("<text ", f'<text data-full="{html.escape(t.name)}" ', 1)
            elif a.kind == "overlap":
                d, lx, ly, _ = path(u, v, bend=20, bow=True)
                out.append(f'<path d="{d}" fill="none" stroke="#2a7f8f" stroke-width="1.3" stroke-dasharray="5 3" marker-end="url(#ao)"/>')
                out.append(f'<text x="{lx:.1f}" y="{ly:.1f}" text-anchor="middle" fill="#2a7f8f" font-weight="700" font-size="10">{html.escape(a.label)}</text>')
            else:
                tf = self.lt[v] - self.et[u] - a.length
                crit = tf <= 1e-9
                col = "#c8553d" if crit else "#9b8f88"
                d, lx, ly, _ = path(u, v, bow=True)
                out.append(f'<path d="{d}" fill="none" stroke="{col}" stroke-width="1.3" stroke-dasharray="4 3" marker-end="url(#{"ac" if crit else "aa"})"/>')
                if a.label:
                    out.append(f'<text x="{lx:.1f}" y="{ly:.1f}" text-anchor="middle" fill="{col}" font-size="10">{html.escape(a.label)}</text>')
        for n in self.order:
            x, y = X(self.et[n]), Y(n)
            crit = crit_node[n]
            ms = n in self.node_ms
            stroke = "#c8553d" if crit else "#9b8f88"
            if ms:
                out.append(f'<path d="M{x} {y - R - 3} L{x + R + 3} {y} L{x} {y + R + 3} L{x - R - 3} {y}Z" fill="#fff" stroke="{stroke}" stroke-width="2"/>')
                out.append(f'<text x="{x}" y="{y + R + 30}" text-anchor="middle" fill="{stroke}" font-size="10" font-weight="700">◆{html.escape("、".join(self.node_ms[n]))}</text>')
            else:
                out.append(f'<circle cx="{x}" cy="{y}" r="{R}" fill="#fff" stroke="{stroke}" stroke-width="{2 if crit else 1.2}"/>')
            out.append(f'<text x="{x}" y="{y + 4}" text-anchor="middle" font-weight="700" fill="#2b2522">{self.no[n]}</text>')
            et, lt = self.et[n], self.lt[n]
            out.append(f'<text x="{x}" y="{y + R + 14}" text-anchor="middle" fill="#8a7f79" font-size="9">{et:g}/{lt:g}</text>')
        out.append("</svg>")
        return "".join(out)
