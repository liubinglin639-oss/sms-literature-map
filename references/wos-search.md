# 检索和导出

## 先选一种方式

按顺序，用第一个能用的：

1. **已有浏览器工具**，能操作用户登录过的 Chrome 或 Edge。例如 Claude in Chrome、Kimi 浏览器扩展（原 Kimi WebBridge）、ChatGPT 或 Codex 自带的。直接用。
2. **能接 MCP 但没有浏览器**，例如 ZCode、OpenCode。请用户装 Playwright 浏览器扩展，并在 MCP 配置里加：

```json
{"mcpServers": {"playwright": {"command": "npx", "args": ["@playwright/mcp@latest", "--extension"]}}}
```

   需要 Node.js。不同客户端的配置字段略有差别，以它的文档为准。

3. **都没有**：把 `检索关键词.md` 给用户，附上下面对应数据库的步骤，请他手动导出后放进 `原始导出/`。最稳，也不花多少时间。

登录由用户自己完成。遇到人机验证停下来请用户处理，不要绕过。按正常人工检索的频率来，不要并发，也不要整库下载，机构订阅通常有使用限制。

## Web of Science

1. 打开 `https://www.webofscience.com/wos/woscc/advanced-search`，等页面完全加载再输入，否则会丢字。贴进去后读一遍。
2. 搜索，记下条数填进 `hits`。报语法错误就改好重跑，只记录成功的那条。
3. Export → Excel → Records from 1 to 末条 → Record Content 选 Full Record。超过页面提示的单次上限就分批，用 `files` 列表。
4. 文件叫 `savedrecs.xls`，在浏览器设置的下载目录，不一定是系统的 Downloads。
5. 记下页面 Editions 里可用的索引，写进 `limits`。没有 CPCI 就说明会议论文不全。

集合号（`#1 OR #2`）单独写一条，不和 `TS=` 混写。

## IEEE Xplore

`https://ieeexplore.ieee.org/search/advanced/command`，贴检索式，搜索后 Export → Results → CSV。

## Scopus

Advanced document search，贴检索式，全选后 Export → CSV，勾上 Abstract 和 Author keywords。

## 知网

高级检索里自己组合中文词，勾选后导出与分析 → 导出文献 → EndNote。

## OpenAlex

`python scripts/sms.py openalex <项目文件夹>`。先到 openalex.org 免费注册，在 `openalex.org/settings/api` 复制密钥，设成环境变量 `OPENALEX_API_KEY`，或存成 `~/.config/sms-literature-map/openalex_key`。密钥由用户自己设置，不要写进 `project.json`，因为项目文件夹可能会分享。

默认每组取相关度最高的 200 条，`--max` 可以调。没有密钥时每组最多 100 条。截断的组会在 `检索关键词.md` 里注明总数。

## 文件命名

`原始导出/` 里写成 `WOS1-名称-条数.xls`。下载用户没要求下载的文件之前先问。

## 引文追溯

在 WoS 里选中纳入论文，导出含参考文献的纯文本（Full Record and Cited References），取出 DOI，挑相关的用 `DO=(... OR ...)` 回查并导出。没有 DOI 的参考文献查不到，要写明数量。
