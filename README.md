# sms-literature-map

给一篇论文、一组关键词或一个研究方向，让 AI 助手自动写出多组检索式，去学术数据库搜文献，逐篇筛选和归类，最后画出 SMS（systematic mapping study，系统文献映射）气泡图。

> **In English:** An agent skill for systematic mapping studies. It turns a paper, keywords or a topic into multiple search queries for Web of Science, OpenAlex, IEEE Xplore and Scopus, merges the exports, supports screening and coding, filters by industry, journal ranking and warning lists, and draws the bubble chart. Documentation is in Chinese; charts come in English and bilingual versions.

![示例图，数据是虚构的](docs/example-A.png)

*A 版示例。图中数据是随机生成的，只用来展示版式。*

## 目录

- [它能做什么](#它能做什么)
- [流程](#流程)
- [安装](#安装)
- [第一次使用](#第一次使用)
- [选数据库](#选数据库)
- [接上浏览器](#接上浏览器)
- [检索式怎么生成](#检索式怎么生成)
- [按行业、分区和预警筛选](#按行业分区和预警筛选)
- [会得到哪些文件](#会得到哪些文件)
- [气泡图怎么看](#气泡图怎么看)
- [不用 AI，直接跑脚本](#不用-ai直接跑脚本)
- [常见问题](#常见问题)
- [局限](#局限)
- [数据来源和参考文献](#数据来源和参考文献)
- [许可证](#许可证)

## 它能做什么

- **一次写出多组检索式。** 每个行业一组，再加严格、放宽、结果词、题名补检、综述五组，并按各数据库的语法分别写好，可以直接粘贴。
- **数据库自己选。** Web of Science、OpenAlex、IEEE Xplore、Scopus、中国知网、Google Scholar。
- **保存每次搜到的原始表格。** 每组检索对应一个导出文件，以后能查、能补。
- **跨库去重。** 同一篇论文在几个库都搜到时合并成一条，并补上缺的摘要。
- **先广搜，后筛选。** 行业、年份、分区、预警都在最后一步才过滤，改主意不用重读论文。
- **去掉的论文有记录。** 每篇为什么被去掉、每一步剩多少篇，都写在表里，可以直接用来写论文的方法部分。
- **图和表对得上。** 气泡数字由标注表算出来，每个气泡都能查到是哪几篇。

## 流程

```mermaid
flowchart TD
  A[论文 / 关键词 / 方向] --> B[写纳入标准和概念词表]
  B --> C{你确认一次}
  C --> D[自动生成多组检索式]
  D --> E[检索并导出]
  E --> F[合并去重，标注分区和预警]
  F --> G[种子论文搜到了吗]
  G -- 没有，补词 --> D
  G -- 搜到了 --> H[逐篇读摘要，判定和归类]
  H --> I[按行业、分区、预警去掉]
  I --> J[气泡图和各种表]
```

AI 负责写词表、读摘要和归类；去重、匹配分区、计数和画图由脚本完成，不靠 AI 心算。

## 安装

### 0. 新电脑先装 git 和 Python

已经有的跳过。Windows PowerShell：

```powershell
winget install -e --id Git.Git
winget install -e --id Python.Python.3.12
```

装完重开终端和 AI 客户端，再运行 `git --version` 和 `python --version`，两条都显示版本号才算装好。如果输入 `python` 弹出微软商店，说明 Python 还没装好。

### 1. 放进技能目录

这是一个 [Agent Skills](https://agentskills.io) 格式的技能，能读文件、能运行命令的 AI 客户端基本都能用。

**Kimi Code、OpenCode、ZCode**（三家都会读同一个目录，装一次即可）

Windows PowerShell：

```powershell
git clone https://github.com/liubinglin639-oss/sms-literature-map.git "$HOME\.agents\skills\sms-literature-map"
```

macOS 或 Linux：

```bash
git clone https://github.com/liubinglin639-oss/sms-literature-map.git ~/.agents/skills/sms-literature-map
```

**其他客户端**

| 客户端 | 放到哪里 |
|---|---|
| Claude Code | `~/.claude/skills/sms-literature-map/` |
| Codex | `~/.codex/skills/sms-literature-map/` |
| Claude 网页版和桌面版 | 下载本仓库的 zip，在技能设置里上传 |
| DeepSeek | 它是模型，不是客户端。在 OpenCode 或 Claude Code 里接入 DeepSeek，再按那个客户端的位置安装 |

文件夹名要保持 `sms-literature-map`，`SKILL.md` 要直接在这个文件夹下面，不要多套一层。装好后重启客户端。

没装 git 的话，点本页的 Code → Download ZIP，解压后把文件夹改名为 `sms-literature-map`，再放到上面的位置。

只能聊天、不能运行命令的网页版用不了这个技能。

### 2. 装 Python 依赖

需要 Python 3.9 或更高版本。

```bash
pip install openpyxl xlrd playwright
playwright install chromium
```

`playwright` 只用来把图存成 PNG。没装也会生成 SVG 矢量图。

### 3. 申请 OpenAlex 密钥（可选，推荐）

OpenAlex 是免费的学术数据库，脚本可以自动搜，不用浏览器。到 [openalex.org](https://openalex.org) 注册，在 [设置页](https://openalex.org/settings/api) 复制密钥，然后设成环境变量。

Windows PowerShell（设置后重开终端）：

```powershell
setx OPENALEX_API_KEY "你的密钥"
```

macOS 或 Linux：

```bash
export OPENALEX_API_KEY="你的密钥"
```

没有密钥时，每组最多取 100 条。不要把密钥写进 `project.json`，也不要传到 GitHub。

## 第一次使用

直接用平常的话说：

> 按 SMS 流程做一下：输电线路缺陷检测。WoS 和 OpenAlex 都搜，只留电力行业，去掉四区和预警期刊。

> 从这篇论文出发做一张 SMS 图，数据库只用 OpenAlex。（附上 PDF）

> 我的关键词是 digital twin、substation、fault diagnosis，帮我写检索式，搜完画图。

> 在上次的项目里补搜 IEEE Xplore，再更新图。

它会先把纳入标准、词表、数据库、要保留的行业和分区规则一次性给你确认。**这一步请认真看**，后面改口径要重读全部论文。

第一次可以先只用 OpenAlex 跑一个小题目，熟悉流程。

## 选数据库

| 数据库 | 怎么搜 | 长处 | 短处 |
|---|---|---|---|
| Web of Science | 浏览器或手动导出 | 检索精确，可重复，期刊有把关 | 要学校权限；不少学校没买会议论文索引 |
| OpenAlex | 脚本自动 | 免费，含会议论文和预印本，多数带摘要 | 收录宽，不相关的多 |
| IEEE Xplore | 浏览器或手动导出 | 工科会议论文全 | 只有 IEEE 和合作出版社 |
| Scopus | 浏览器或手动导出 | 比 WoS 宽 | 要学校权限 |
| 中国知网 | 手动导出 | 中文论文 | 要另写中文检索式 |
| Google Scholar | 手动导出 | 收录最宽，适合补漏 | 没有官方接口，导出不带摘要，结果不稳定 |

工科题目建议 WoS 加 OpenAlex。只认 SCI 论文就只用 WoS。

Google Scholar 只适合补漏，不要单独用。本技能不自动抓取它。

**能导入的格式：** WoS 的 xls 和 xlsx，CSV，制表符文本，RIS，BibTeX，EndNote（知网导出时选 EndNote）。自己整理的表只要有"题名"这一列也行。

## 接上浏览器

WoS、IEEE Xplore 和 Scopus 要在你登录过的浏览器里搜。三种办法，选一种：

1. **用现成的浏览器扩展。** Claude 和 ChatGPT 有自己的；Kimi 有 [Kimi 浏览器扩展](https://www.kimi.com/help/kimi-browser-extension/kimi-browser-extension-introduction)（原名 Kimi WebBridge），也能给其他本地助手用。
2. **接 Playwright MCP。** 适合 ZCode、OpenCode 等支持 MCP 的客户端。先装 Node.js 和 [Playwright 浏览器扩展](https://playwright.dev/mcp/configuration/browser-extension)，再加入配置，然后重启客户端。

   ZCode 写在用户级的 `~/.zcode/cli/config.json`，文件里已有的内容要保留。Windows 这样写，macOS 和 Linux 把 `command` 改成 `npx`，去掉 `/c` 和 `npx` 两个参数：

   ```json
   {
     "mcp": {
       "servers": {
         "playwright": {
           "command": "cmd",
           "args": ["/c", "npx", "-y", "@playwright/mcp@latest", "--extension"],
           "env": {}
         }
       }
     }
   }
   ```

   其他客户端多用下面这种写法，字段名以它的文档为准：

   ```json
   {
     "mcpServers": {
       "playwright": {
         "command": "npx",
         "args": ["@playwright/mcp@latest", "--extension"]
       }
     }
   }
   ```

3. **手动导出。** 什么都不用装：把 `检索关键词.md` 里的检索式贴进数据库，导出后放进 `原始导出` 文件夹。各库的点击步骤在 [`references/wos-search.md`](references/wos-search.md)。

登录和人机验证请自己完成。按正常人工检索的频率使用，不要批量下载，机构订阅通常有使用限制。

## 检索式怎么生成

先把题目拆成五类词，填进 `project.json` 的 `concepts`：

```json
{
  "objects": {
    "电力": ["wiring diagram*", "electrical drawing*"],
    "电子电路": ["circuit diagram*", "circuit schematic*"]
  },
  "actions": ["recogni*", "digitiz*", "digitis*"],
  "results": ["topolog*", "netlist*"],
  "methods": ["deep learning", "graph*"],
  "exclude": ["neuron*"]
}
```

再自动组合成多组：

| 组 | 逻辑 | 为什么需要 |
|---|---|---|
| 每个行业一组 | 对象 NEAR/10 动作 | 看出哪个行业论文多，也方便以后按行业取舍 |
| 严格 | 对象 NEAR/10 动作，且有结果词 | 最贴题 |
| 放宽 | 对象 NEAR/15 动作，且有方法词 | 找回没写结果词的论文 |
| 结果词 | 对象 NEAR/10 结果词 | 找回用了少见动作词的论文 |
| 题名补检 | 只看题名 | 核对 |
| 综述 | 综述类文献 | 找已有综述，顺着参考文献往回查 |

比如"严格"组在 Web of Science 里是这样：

```text
TS=(("wiring diagram*" OR "electrical drawing*" OR "circuit diagram*" OR "circuit schematic*") NEAR/10 (recogni* OR digitiz* OR digitis*)) AND TS=(topolog* OR netlist*) NOT TS=(neuron*)
```

OpenAlex 没有对应的邻近检索，改成"同时出现在题名或摘要"，行业组都要求有结果词，省去严格、放宽和结果词三组。只有一个行业时，对象词会自动拆成几组。IEEE Xplore 每条最多 25 个词、10 个通配符，会自动拆成多条短的。

你已经有检索式的话，也可以直接加进去一起用。

## 按行业、分区和预警筛选

运行一次 `journals`，会从 [hitfyd/ShowJCR](https://github.com/hitfyd/ShowJCR) 下载期刊数据，总表里就会多出这些列：

| 列 | 内容 |
|---|---|
| 新锐2026 | 《新锐期刊分区表》2026 版大类分区 |
| 中科院2025 | 中科院分区表升级版 2025 大类分区 |
| JCR2025 | JCR 分区，跨多个学科时取最高的 Q |
| 影响因子2025 | JCR 影响因子 |
| 预警记录 | 2020、2021、2023、2024、2025 年国际期刊预警名单，加新锐 2026 的 Under Review |

**默认只标注，不去掉。** 想去掉就在 `filters` 里写：

| 设置 | 作用 | 例子 |
|---|---|---|
| `industries` | 只留这些行业，空着表示全留 | `["电力"]` |
| `year_from`、`year_to` | 年份范围 | `2015`、`null` |
| `zone_table` | 用哪张分区表 | `"新锐2026"` 或 `"中科院2025"` |
| `drop_zones` | 去掉哪些区 | `["4区"]` |
| `drop_jcr` | 去掉哪些 Q | `["Q4"]` |
| `drop_warning` | 去掉预警期刊 | `true` |
| `warning_years` | 看哪几版名单 | `["2025", "新锐2026", "自备名单"]` |
| `drop_unlisted` | 去掉分区表里没有的，会议论文也会被去掉 | `false` |

请注意：

- **中科院分区和 JCR 分区不是一回事**，同一本期刊常常不同。先问清学校认哪种。
- 2026 年起预警改为新锐分区表里的 Under Review 标记，年中可能更新。有更新的名单时，把 ISSN 填进 `warning_issn`。
- 期刊改过名会匹配不上，填进 `journal_alias`。
- 分区评价的是期刊，不是单篇论文。按分区去掉论文会让综述结果有偏差，写论文时要说明。

## 会得到哪些文件

```text
你的项目/
├── project.json              全部设置、检索式和标注，补搜时接着用
├── 检索关键词.md              词表和每组检索式，带命中数和新增数
├── 原始导出/                  每组检索导出的原始表
├── 合并去重总表.xlsx          全部论文，标明来源、分区、预警、筛选结果和判定依据
├── 筛选清单.xlsx              筛选流程、入图的、被去掉的、要看全文的
├── SMS标注表.xlsx             逐篇归类、气泡计数、分类定义
├── SMS气泡图-A-英文.png/.svg
└── SMS气泡图-A-中英对照.png/.svg
```

`SMS标注表.xlsx` 里的数字是公式，用 Excel 或 WPS 打开就会算出来。

## 气泡图怎么看

- **中间纵轴**是研究关注点，从你纳入的论文里归纳，每个题目都不同。
- **左边**是贡献类型：度量与数据集、工具、模型、方法、流程。
- **右边**是研究类型：实践评价、验证研究、方案提出、观念与框架、经验报告、观点文章。
- **气泡面积**和篇数成正比，圆里是篇数，旁边是占这一侧的比例。
- 一篇论文可以落在多个关注点和贡献类型，所以气泡加起来会比论文数多。

有两种版式。A 版参照 Petersen 等 2008，默认使用。B 版参照 Engström 和 Runeson 2011，只标篇数，说"也出 B 版"就行。

![B 版示例，数据是虚构的](docs/example-B.png)

研究类型最容易标错：提出了方法**并且做了实验**的论文是"验证研究"，不是"方案提出"。完整判定规则在 [`references/sms-rules.md`](references/sms-rules.md)。

## 不用 AI，直接跑脚本

在技能文件夹里运行，`我的项目` 换成你的文件夹：

```bash
python scripts/sms.py init 我的项目        # 建文件夹和 project.json
# 编辑 project.json，填好 concepts 和 sources
python scripts/sms.py plan 我的项目        # 生成检索式
python scripts/sms.py openalex 我的项目    # 自动搜 OpenAlex，其他库自己导出
python scripts/sms.py journals             # 下载分区和预警数据，一次就够
python scripts/sms.py merge 我的项目       # 合并去重
python scripts/sms.py dump 我的项目 --todo # 看还没判定的摘要
# 在 project.json 的 papers 里填判定和归类
python scripts/sms.py check 我的项目       # 查漏标和错标
python scripts/sms.py build 我的项目 --style A,B
```

手动导出的文件放进 `原始导出`，再在 `queries` 里对应那组填上文件名 `file` 和命中数 `hits`。

仓库里的文件：

| 文件 | 作用 |
|---|---|
| `SKILL.md` | 给 AI 看的流程 |
| `references/` | 检索式写法、数据库、导出步骤、分区规则、归类规则 |
| `scripts/sms.py` | 命令入口 |
| `scripts/sources.py` | 生成检索式、搜 OpenAlex、读各种导出表 |
| `scripts/journals.py` | 分区和预警匹配 |
| `scripts/chart.py` | 画图 |
| `assets/project-template.json` | 新项目的模板 |

## 常见问题

**客户端里找不到这个技能。**
检查 `SKILL.md` 是不是直接在 `sms-literature-map` 文件夹下。解压 zip 时常会多套一层。然后重启客户端。

**下载分区数据失败。**
多半是连不上 GitHub。手动下载 [ShowJCR](https://github.com/hitfyd/ShowJCR)，再运行 `python scripts/sms.py journals --from "解压后的 中科院分区表及JCR原始数据文件 文件夹"`。

**提示页面条数和导出条数不一致。**
通常是没有导全。WoS 单次导出有上限，分批导出后用 `files` 列表填多个文件名。

**有些论文的分区是"未收录"。**
会议论文和预印本没有分区，这是正常的。如果是期刊，可能改过名，填进 `journal_alias`。

**图上的中文是方框。**
系统缺中文字体。Windows 和 macOS 一般自带，Linux 装 `fonts-noto-cjk`。

**搜出来太多，读不完。**
先看"严格"组和各行业组，把"放宽"组放到最后。OpenAlex 默认每组只取最相关的 200 条，可以用 `--max` 调小。

**能换成别的 AI 模型吗？**
能。不过筛选质量看模型。换模型后先挑 20 篇和原来的结果比一下。

## 局限

- 归类默认只看题名和摘要，由 AI 一次完成。正式发表前应该有第二个人抽查，尤其是中间的关注点分类。
- 检索式不能保证搜全。用种子论文检验，再做引文追溯。
- 图上的空格只说明"这批检索结果里没有"，不等于研究空白。
- 分区和预警数据是转载的，只用于初筛。投稿、结题和评奖以学校图书馆和官方查询为准。
- 已跑通的流程：Web of Science 用一个真实项目搜过 11 条检索式，669 条记录从合并、去重、筛选到出图全部完成，自动生成的 10 条检索式也在网站上逐条搜过，全部可用；IEEE Xplore 在 ZCode（Windows）里用 Playwright 自动检索和导出，50 条记录一直做到出图；OpenAlex 在 ZCode 里从写检索式做到出图。遇到问题欢迎提 Issue。

## 数据来源和参考文献

- 期刊分区、JCR 和预警数据：用时从 [hitfyd/ShowJCR](https://github.com/hitfyd/ShowJCR) 下载，不包含在本仓库，权利归原发布方。
- 文献数据：[OpenAlex](https://openalex.org) 和各数据库，使用时请遵守它们的条款。
- 气泡图方法：
  - K. Petersen, R. Feldt, S. Mujtaba, M. Mattsson. Systematic Mapping Studies in Software Engineering. EASE 2008.
  - E. Engström, P. Runeson. Software product line testing – a systematic mapping study. *Information and Software Technology* 53(1), 2011.

## 许可证

代码和文档用 [MIT 许可证](LICENSE)，可以自由使用、修改和分发，保留署名即可。许可证不包括上面提到的第三方数据。
