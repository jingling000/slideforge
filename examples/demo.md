---
title: 检索增强生成（RAG）
subtitle: 从检索到生成的工程实践
author: 张三 · 算法团队
date: 2026 年 12 月
theme: midnight
footer: RAG 技术分享
---

# 为什么要做检索增强

大模型的知识停留在训练语料的时间点，且无法访问企业私有数据。

- **知识时效**：参数化知识无法随时更新
- **可溯源**：生成结果需要引用出处，便于审核
- **成本**：微调一次大模型的代价远高于维护一个索引

> 检索负责「找得到」，生成负责「讲得清」，两者缺一不可。

---

# 整体链路

<!-- layout: bullets -->

1. 文档解析与切分（chunking）
2. 向量化与索引（embedding + ANN）
3. 召回与重排（recall + rerank）
4. 上下文拼装与生成（prompt + LLM）

召回质量决定上限，重排决定精度，生成决定可读性。

---

<!-- layout: image -->

# 效果对比

![不同检索方案的召回率与延迟对比](assets/benchmark.png)

混合检索在 Recall@20 上比纯 BM25 高 **25** 个百分点，延迟只增加 29ms。

---

# 检索打分

查询 $q$ 与文档 $d$ 的相关性由稠密与稀疏两路分数加权得到：

$$
s(q, d) = \alpha \cdot \cos\big(E(q), E(d)\big) + (1 - \alpha) \cdot \text{BM25}(q, d)
$$

重排阶段使用交叉编码器：

$$
P(y=1 \mid q, d) = \sigma\big(W_2 \cdot \text{GELU}(W_1 [E(q); E(d)] + b_1) + b_2\big)
$$

---

# 索引构建

```python
from rag.index import VectorIndex

index = VectorIndex(dim=1024, metric="cosine")

for chunk in split_documents(docs, size=512, overlap=64):
    index.add(chunk.id, embed(chunk.text), payload=chunk.meta)

index.build(kind="hnsw", m=32, ef_construction=200)
```

切分粒度建议 300–600 token，重叠 10%–15%。

---

# 不同切分策略的影响

| 策略 | 平均块长 | Recall@20 | 生成质量 | 备注 |
| --- | --- | --- | --- | --- |
| 固定窗口 | 512 | 72.4% | 一般 | 实现简单，易切断语义 |
| 按段落 | 287 | 78.1% | 较好 | 依赖文档结构 |
| 语义切分 | 402 | 86.7% | 最好 | 需要额外的模型开销 |
| 父子块 | 128 / 1024 | 84.2% | 好 | 索引小块、生成大块 |

---

# 工程取舍

左边是效果，右边是成本：

- 召回数量 top-k：8 → 20，Recall +6pt，token 成本 ×2.4
- 重排模型：bge-reranker-base，单次 12ms
- 缓存：相同 query 命中率约 18%

<!-- col -->

$$
\text{cost} \approx k \cdot L + C_{\text{rerank}}
$$

$$
k^{*} = \argmin_{k} \frac{\text{cost}(k)}{1 - \text{miss}(k)}
$$

---

# 踩过的坑

<!-- layout: bullets -->

- 向量库默认归一化与模型的 `normalize_embeddings` 不一致，导致余弦相似度失真
- 长文档直接送入 LLM 会触发截断，答案后半段凭空编造
- 多语言混排时 BM25 分词器需要显式指定语言

<!-- notes: 这里可以补充线上事故的具体时间线和修复过程。 -->

---

<!-- layout: end -->

# 谢谢

代码与示例：`github.com/jingling000/slideforge`
