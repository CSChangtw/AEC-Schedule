#!/usr/bin/env bash
# 組出可直接託管的靜態網站到 _site/：
#   /            跨河橋梁進度模擬器（simulator/index.html）
#   /reports/    示範報告（進度計畫、進度預警、機率工時）
#   /manual.html 設計、部署及操作手冊
# 用法：bash platforms/web/build_site.sh [輸出資料夾，預設 _site]
set -euo pipefail
cd "$(dirname "$0")/../.."
OUT="${1:-_site}"
EX=construction-schedule-tw/examples
mkdir -p "$OUT/reports"
cp simulator/index.html "$OUT/index.html"
cp "$EX/進度計畫報告.html" "$OUT/reports/plan.html"
cp "$EX/進度預警報告.html" "$OUT/reports/tracking.html"
cp "$EX/機率工時/進度計畫報告.html" "$OUT/reports/probability.html"
cp "docs/工程進度管理系統Agent手冊.html" "$OUT/manual.html"
cat > "$OUT/reports/index.html" <<'HTML'
<!DOCTYPE html>
<html lang="zh-Hant"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>示範報告｜工程進度規劃助理</title>
<style>body{font-family:"Noto Sans TC","PingFang TC","Microsoft JhengHei",sans-serif;max-width:720px;margin:48px auto;padding:0 20px;color:#1f2328;line-height:1.7}
a{color:#c2410c}li{margin:.4em 0}</style></head><body>
<h1>示範報告：跨河橋梁 120 m</h1>
<p>由工程進度規劃助理的排程引擎產生。數值為操作練習用的假設資料。</p>
<ul>
<li><a href="plan.html">進度計畫報告</a>：要徑、甘特圖、節點圖／箭線圖切換、里程碑、子計畫、資源、成本—工期</li>
<li><a href="tracking.html">進度預警報告</a>：2027-02-18 狀態日的偏差分析、預警分級與糾偏方案</li>
<li><a href="probability.html">機率工時報告</a>：PERT 三時估計與蒙地卡羅工期分佈</li>
</ul>
<p><a href="../manual.html">設計、部署及操作手冊</a>　<a href="../">← 回到進度模擬器</a></p>
</body></html>
HTML
echo "網站已輸出到 $OUT/"
