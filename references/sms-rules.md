# SMS 气泡图的规则

## 出处

- **A 版**：Petersen, Feldt, Mujtaba, Mattsson, "Systematic Mapping Studies in Software Engineering", EASE 2008，图 3。这种画法的原始出处。
- **B 版**：Engström, Runeson, "Software product line testing – a systematic mapping study", Information and Software Technology 53(1), 2011，图 2。遵循 Petersen 的指南，只是样式不同。

## 原文规定的

- 两个散点图共用中间的纵轴，左边是贡献类型，右边是研究类型。
- 气泡在两个类别的交点，大小和该格篇数成比例。
- 从摘要提关键词，归并成类；标注过程中可以增加、合并、拆分类别。

## 原文没有规定、这里采用的

- 气泡**面积**和篇数成正比（半径 = k√n），两侧同一个 k。用直径成比例会夸大差距。
- 百分比 = 该格篇数 ÷ 这一侧所有气泡之和。这是从原图数字反推的，原图有几处印错。
- 一篇可以落在多个关注点和贡献类型，所以气泡合计大于论文数。
- Metric 并入数据集，写作 Metric / Dataset。用户要求和原版一致就改回 Metric。

## 研究类型判定

按顺序问：

1. 在真实工程或实际使用中用过，并评价了效果？→ 实践评价研究 Evaluation
2. 有实验、仿真或数据集评测，但没投入使用？→ 验证研究 Validation。用真实数据离线测准确率也归这里
3. 提出新方案，没有实证？→ 方案提出 Solution Proposal
4. 提出分类体系或概念框架？→ 观念与框架 Philosophical
5. 作者讲自己的实践经验？→ 经验报告 Experience
6. 只表达看法？→ 观点文章 Opinion

摘要里没有任何实验、数据或评测的，不要标 Validation。

常见错误是把"提出方法并做了实验"的论文归为 Solution Proposal。它有实证，应归 Validation。工科论文因此大多落在 Validation，这是正常结果，不要为了好看分散开。

## 关注点

- 从纳入论文归纳，不照搬别的综述。
- 按同一个标准切分，写“研究解决哪一步、做到哪一层”，不要按“用了什么方法”分，方法已经在左边的贡献类型里。
- 不设“摘要未说明”“其他”这类空类别。摘要没写清就按写明的内容归类，或放到看全文再定。
- 某类只有一两篇时考虑合并，除非它就是用户关心的点。
- 某类超过一半时考虑拆分，否则图看不出差别。
