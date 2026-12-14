"""產生《工程進度管理系統 Agent 設計、部署及操作手冊》單一 HTML 檔（圖片以 base64 內嵌）。

用法：python3 docs/manual/build.py
輸出：docs/工程進度管理系統Agent手冊.html
"""
from __future__ import annotations

import base64
import html
import io
import re
import sys
from pathlib import Path

from PIL import Image

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
SHOTS = ROOT / "docs" / "screenshots"
OUT = ROOT / "docs" / "工程進度管理系統Agent手冊.html"
sys.path.insert(0, str(HERE))
import diagrams  # noqa: E402

VERSION = "1.0"
DATE = "2026-12-14"
SITE = "https://cschangtw.github.io/AEC-Schedule/"
REPO = "https://github.com/CSChangtw/AEC-Schedule"
ARTIFACT = "https://claude.ai/artifact/3v4CaLXsW9EhU3R2W6QJbR"


def png_b64(path: Path, max_w: int = 1600) -> str:
    im = Image.open(path)
    im = im.convert("RGB") if im.mode not in ("RGB", "RGBA") else im
    if im.width > max_w:
        im = im.resize((max_w, round(im.height * max_w / im.width)), Image.LANCZOS)
    buf = io.BytesIO()
    im.save(buf, "WEBP", quality=80, method=6)
    return "data:image/webp;base64," + base64.b64encode(buf.getvalue()).decode(), im.width, im.height


def svg_b64(svg: str) -> str:
    return "data:image/svg+xml;base64," + base64.b64encode(svg.encode("utf-8")).decode()


def find_shot(name: str) -> Path:
    for d in (SHOTS, HERE / "shots"):
        p = d / f"{name}.png"
        if p.exists():
            return p
    raise SystemExit(f"找不到圖片：{name}")


def figure(m: re.Match) -> str:
    key, cap = m.group(1), m.group(2)
    narrow = key.endswith("!")
    key = key.rstrip("!")
    if key.startswith("圖:"):
        svg = diagrams.ALL[key[2:]]()
        w, h = map(int, re.search(r'viewBox="0 0 (\d+) (\d+)"', svg).groups())
        src = svg_b64(svg)
    else:
        src, w, h = png_b64(find_shot(key), 900 if narrow else 1600)
    cls = ' class="narrow"' if narrow else ""
    return (f'<figure{cls}><img src="{src}" width="{w}" height="{h}" alt="{html.escape(cap)}" loading="lazy">'
            f'<figcaption>{cap}</figcaption></figure>')


BODY = (HERE / "content.html").read_text(encoding="utf-8")


def number(body: str) -> str:
    """h2 編為「第 N 章」、h3 編為「N.M」，並把 <a href="#id">§…</a> 換成對應編號。"""
    nums, ch, sec = {}, 0, 0

    def h2(m):
        nonlocal ch, sec
        ch, sec = ch + 1, 0
        nums[m.group(1)] = f"第 {ch} 章"
        return f'<h2 id="{m.group(1)}"><span class="no">第 {ch} 章</span>'

    def h3(m):
        nonlocal sec
        sec += 1
        nums[m.group(1)] = f"{ch}.{sec}"
        return f'<h3 id="{m.group(1)}">{ch}.{sec} '

    body = re.sub(r'<(h[23]) id="([^"]+)">', lambda m: (h2 if m.group(1) == "h2" else h3)(
        type("M", (), {"group": lambda self, i, g=m.group(2): g})()), body)
    missing = set(re.findall(r'<a href="#([^"]+)">§', body)) - set(nums)
    if missing:
        raise SystemExit(f"交互參照找不到章節：{missing}")
    return re.sub(r'<a href="#([^"]+)">§', lambda m: f'<a href="#{m.group(1)}">{nums[m.group(1)]}', body)


def build() -> None:
    body = number(BODY)
    body = re.sub(r"\{\{img:([^|}]+)\|([^}]+)\}\}", figure, body)
    # 目錄：依 h2／h3 的 id 產生
    toc, open_sub = [], False
    for lv, hid, title in re.findall(r'<h([23]) id="([^"]+)"[^>]*>(.*?)</h\1>', body):
        text = re.sub(r"<[^>]+>", "", title.replace("</span>", "</span>　"))
        if lv == "2":
            if open_sub:
                toc.append("</ol></li>")
            toc.append(f'<li><a href="#{hid}">{text}</a><ol>')
            open_sub = True
        else:
            toc.append(f'<li><a href="#{hid}">{text}</a></li>')
    if open_sub:
        toc.append("</ol></li>")
    page = (HERE / "template.html").read_text(encoding="utf-8")
    page = (page.replace("{{TOC}}", "\n".join(toc)).replace("{{BODY}}", body)
            .replace("{{VERSION}}", VERSION).replace("{{DATE}}", DATE)
            .replace("{{SIM}}", SITE + "simulator/").replace("{{SITE}}", SITE).replace("{{REPO}}", REPO).replace("{{ARTIFACT}}", ARTIFACT))
    OUT.write_text(page, encoding="utf-8")
    print(f"{OUT}  {OUT.stat().st_size / 1024 / 1024:.2f} MB")


if __name__ == "__main__":
    build()
