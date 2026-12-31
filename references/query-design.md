# 概念词表和检索式

## 填 concepts

```json
"concepts": {
  "objects": {
    "电力": ["wiring diagram*", "electrical drawing*", "substation drawing*"],
    "电子电路": ["circuit diagram*", "circuit schematic*", "hand-drawn circuit*"],
    "流程工业": ["piping and instrument*", "P&ID*", "process flow diagram*"]
  },
  "actions": ["recogni*", "digitiz*", "digitis*", "extract*", "pars*", "reconstruct*"],
  "results": ["topolog*", "connectivity", "netlist*", "graph structure*"],
  "methods": ["deep learning", "graph*", "OCR", "rule-based"],
  "exclude": ["neuron*", "protein*"]
}
```

| 部分 | 写什么 |
|---|---|
| objects | 研究处理的东西，**按行业分组**，同一问题在每个行业的叫法都列上。用户只提一个行业时，也主动补上做同类问题的相邻行业 |
| actions | 对它做什么 |
| results | 产出什么，这是判断贴不贴题的关键 |
| methods | 常用方法，用来捞那些没写结果词的论文 |
| exclude | 只排掉实际造成噪声的学科，先搜一次再加 |

- 不用加引号，脚本会加。词尾用 `*`，前面至少留 3 个字母。
- 英美拼写都写，例如 `digitiz*` 和 `digitis*`。
- 每个行业 4 至 12 个对象词。动作词把最重要的放前面，IEEE 只能用前几个。

## plan 会生成什么

| 组 | 逻辑 | 用途 |
|---|---|---|
| 行业 × N | 对象 NEAR/10 动作 | 每个行业单独一组，能看出哪个行业论文多 |
| 严格 | 对象 NEAR/10 动作，且有结果词 | 最贴题，但会漏 |
| 放宽 | 对象 NEAR/15 动作，且有方法词 | 捞没写结果词的论文 |
| 结果词 | 对象 NEAR/10 结果，不限动作 | 捞用了少见动作词的论文 |
| 题名补检 | 题名里有对象和动作或结果 | 核对 |
| 综述 | 对象 NEAR/10 动作或结果，或题名里有对象，且是综述类文献 | 找已有综述，也用来做引文追溯 |

OpenAlex 没有跨词组的邻近检索，改为"同时出现在题名或摘要"，噪声更大。所以它的行业组都要求有结果词，不生成严格、放宽和结果词三组；综述组要求题名里有 review、survey 等词。

只有一个行业时，对象词按顺序每 4 个拆成一组，所以把意思相近的词排在一起。也可以自己写成“行业/子类”。IEEE Xplore 每条最多 25 个词、10 个通配符，脚本会自动拆成多条短的。

在一个已经做完的题目上检验过：自动生成的十组在 WoS 网站上全部能搜，去重后共 2149 条，找回 61 篇纳入论文中的 55 篇。词表是知道答案后写的，新题目会低一些，所以种子检验和引文追溯不能省。

## 检验

- 种子论文要能搜回来。搜不回来先查该刊是否在库里，再看它的题名和摘要用了什么词。
- 前 50 条里几乎没有贴题的，说明太宽；命中不到 20 条且种子有漏，说明太窄。
- 不改动已经跑过的检索式，新词用新的一组。
