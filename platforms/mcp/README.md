# MCP 伺服器：讓其他 AI 助理也能用排程引擎

把 `construction-schedule-tw/scripts/schedule.py` 包成 MCP（Model Context Protocol）工具。支援 MCP 的 AI 助理連上後，就能直接呼叫同一套排程引擎，算出的結果與 Claude 技能版完全一致。

## 提供的工具

| 工具 | 對應步驟 | 說明 |
|---|---|---|
| `get_template` | 2 | 產生作業清單範本（可含跨河橋梁示範資料） |
| `inventory` | 1 | 掃描專案資料夾，產出資料索引表、缺失資訊清單 |
| `plan_schedule` | 3–5 | 工期、要徑、甘特圖、節點圖／箭線圖、里程碑、資源、成本—工期、單時／三時／機率工時；輸出 Excel、Project XML、HTML 報告、基準計畫 |
| `track_progress` | 6 | 偏差分析、高／中／低預警、預測總工期、三種糾偏方案 |
| `split_plan`／`merge_plans` | — | 主計畫拆成子計畫、子計畫合併回主計畫 |
| `read_result` | — | 讀回輸出檔內容（給沒有檔案系統的平台） |
| `read_guide` | — | 查閱六份作業指引 |

伺服器也會把「用詞固定（作業、要徑、甘特圖）」與「不補造資料」的規則一併傳給 AI 助理。

## 安裝

需要 Python 3.10 以上。

```bash
git clone https://github.com/CSChangtw/AEC-Schedule.git
cd AEC-Schedule
pip install -r platforms/mcp/requirements.txt
```

以下設定中的 `/路徑/AEC-Schedule` 請換成實際位置；Windows 寫成 `C:/Users/你/AEC-Schedule`，`python3` 可能要寫成 `python`。

輸出檔預設存到家目錄下的 `AEC-Schedule-輸出` 資料夾，可用環境變數 `AEC_SCHEDULE_WORKDIR` 改位置。

## 各平台設定

### Claude Desktop
「設定 → 開發者 → 編輯設定」，在 `claude_desktop_config.json` 加入：
```json
{
  "mcpServers": {
    "aec-schedule": {
      "command": "python3",
      "args": ["/路徑/AEC-Schedule/platforms/mcp/server.py"]
    }
  }
}
```

### Claude Code
```bash
claude mcp add aec-schedule -- python3 /路徑/AEC-Schedule/platforms/mcp/server.py
```
（Claude Code 也可直接安裝技能包 `dist/construction-schedule-tw.skill`，兩者擇一即可。）

### Cursor
`~/.cursor/mcp.json`（全域）或專案內 `.cursor/mcp.json`，內容與 Claude Desktop 相同。

### VS Code（GitHub Copilot 代理模式）
用 VS Code 開啟本 repo 即可：`.vscode/mcp.json` 已設定好。在 Copilot Chat 切到「Agent」模式，工具清單會出現 aec-schedule。
在其他專案使用時，把下列內容放進該專案的 `.vscode/mcp.json`：
```json
{
  "servers": {
    "aec-schedule": {
      "type": "stdio",
      "command": "python3",
      "args": ["/路徑/AEC-Schedule/platforms/mcp/server.py"]
    }
  }
}
```

### Gemini CLI
`~/.gemini/settings.json`：
```json
{
  "mcpServers": {
    "aec-schedule": {
      "command": "python3",
      "args": ["/路徑/AEC-Schedule/platforms/mcp/server.py"]
    }
  }
}
```

### OpenAI Codex CLI
`~/.codex/config.toml`：
```toml
[mcp_servers.aec-schedule]
command = "python3"
args = ["/路徑/AEC-Schedule/platforms/mcp/server.py"]
```

### ChatGPT（開發者模式連接器）與其他遠端用戶端
ChatGPT 只能連「網路上的」MCP 伺服器，所以要用 HTTP 模式執行，並放在有 HTTPS 的網址後面：

```bash
AEC_SCHEDULE_TOKEN=自訂一組長亂碼 HOST=0.0.0.0 PORT=8000 python3 platforms/mcp/server.py --http
# MCP 端點：http://伺服器:8000/mcp
```

| 環境變數 | 用途 |
|---|---|
| `AEC_SCHEDULE_TOKEN` | 存取權杖；設定後用戶端必須帶 `Authorization: Bearer <權杖>` |
| `HOST`／`PORT` | 監聽位址，預設 `127.0.0.1:8000` |
| `ALLOWED_HOSTS` | 對外網域（逗號分隔），放在反向代理後方時設定，例如 `mcp.example.com` |
| `AEC_SCHEDULE_WORKDIR` | 輸出根目錄 |

HTTP 模式自動開啟沙箱：工具只能讀寫輸出根目錄內的檔案，伺服器上其他檔案碰不到。遠端用戶端沒有共用檔案系統，請用 `plan_schedule` 的 `csv_text` 與 `track_progress` 的 `progress_csv` 直接傳表格，再用 `read_result` 讀回結果。

在 ChatGPT「設定 → 連接器 → 進階 → 開發者模式」新增連接器，網址填 `https://你的網域/mcp`。ChatGPT 連接器若無法帶自訂權杖標頭，就只能不設 `AEC_SCHEDULE_TOKEN`；這時任何知道網址的人都能使用，建議只在測試期間短暫開放，或放在公司內網。

## 驗證狀態

- 已用 MCP 官方 Python 用戶端測試 stdio 與 HTTP 兩種模式（MCP SDK 1.30 與 2.3 皆通過）：八個工具全部可呼叫，跨河橋梁示範的結果與命令列一致（總工期 103 天），沙箱會擋下根目錄外的路徑，未帶權杖會回 401。
- 上面各平台的設定檔格式依各平台文件撰寫，未在 Claude Desktop、Cursor、VS Code、Gemini CLI、Codex、ChatGPT 實機測試；平台改版時設定位置可能變動，以平台官方說明為準。
