# sms-literature-map

给一篇论文、一组关键词或一个研究方向，自动生成多组检索式，搜文献，筛选，最后画出 SMS（systematic mapping study）气泡图。

- 检索：Web of Science、OpenAlex、IEEE Xplore、Scopus、知网、Google Scholar，自己选
- 筛选：行业、年份、新锐或中科院分区、JCR 分区、国际期刊预警名单
- 输出：检索关键词、每次导出的原始表、合并总表、筛选清单、标注表、气泡图（英文和中英对照）

## 安装

把整个文件夹放进对应目录，文件夹名保持 `sms-literature-map`，然后重启客户端。

| 客户端 | 目录（`~` 是用户主目录，Windows 上是 `C:\Users\你的用户名`） |
|---|---|
| Kimi Code、OpenCode、ZCode | `~/.agents/skills/sms-literature-map/`，三家都会读这里 |
| Claude Code | `~/.claude/skills/sms-literature-map/` |
| Codex | `~/.codex/skills/sms-literature-map/` |
| Claude 网页版和桌面版 | 上传 `.skill` 或 zip 包 |

DeepSeek 是模型，放在 OpenCode 或 Claude Code 里用。只能聊天、不能读文件和运行命令的网页版用不了。

依赖：

```bash
pip install openpyxl xlrd playwright
playwright install chromium
```

## 使用

> 按 SMS 流程做一下：输电线路缺陷检测。只要电力行业，去掉四区和预警期刊。

> 从这篇论文出发做一张 SMS 图，WoS 和 OpenAlex 都搜。

## 浏览器

WoS、IEEE、Scopus 需要在登录过的浏览器里搜。Claude、ChatGPT、Kimi 有自己的浏览器扩展；ZCode、OpenCode 可以接 Playwright MCP；都没有就手动导出。步骤在 `references/wos-search.md`。

OpenAlex 不需要浏览器，但要一个免费密钥。

## 数据来源

期刊分区、JCR 和预警数据用时从 [hitfyd/ShowJCR](https://github.com/hitfyd/ShowJCR) 下载，不包含在本仓库里，权利归原发布方。只适合初筛，正式结论以官方查询为准。

气泡图版式参照 Petersen 等（EASE 2008）和 Engström、Runeson（IST 2011）。
