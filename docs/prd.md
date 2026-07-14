# 鸿蒙文档中心 llms 全量 Markdown 获取与目录还原 PRD

## 1. 文档信息

| 项目 | 内容 |
| --- | --- |
| 项目名称 | doccenter-llms |
| 文档版本 | v0.1 |
| 项目目录 | 仓库根目录 |
| 主索引地址 | `https://developer.huawei.com/config/llms.txt?72` |
| 二级索引地址规则 | `https://developer.huawei.com/consumer/cn/llms/docs-{alias}.txt` |
| 文档正文来源 | 二级 llms 中的 `.md` 链接 |

## 2. 背景

HarmonyOS Developer 鸿蒙文档中心已经发布面向 LLM、Agent 和知识库入库的主索引 `llms.txt`。该主索引按鸿蒙文档中心导航组织：一级目录下挂二级文档集合，每个二级集合对应一个 `docs-{alias}.txt` 文件。

本工具从鸿蒙文档中心 `llms.txt` 出发，自动获取全量二级 llms，再从二级 llms 获取所有 Markdown 文档地址，并按文档目录层级下载和落盘。同时生成 Excel 清单，保留每篇 Markdown 的地址、所属一级目录、二级目录名称、二级别名、二级 llms 地址、拆分后的各级目录字段，方便后续统计、透视和核对。是否在输出目录、Excel 和 `tree.json` 中去掉二级目录名称做成配置项，默认不开启，即默认保留二级目录名称。

## 3. 目标

1. 从鸿蒙文档中心 `llms.txt` 自动发现全部二级 llms。
2. 从二级 llms 自动解析全部 Markdown 文档地址。
3. 默认按“一级目录 -> 二级目录 -> 三级及以下目录 -> 文档”的模型还原输出目录，并支持配置为“一级目录 -> 三级及以下目录 -> 文档”。
4. 下载全部 `.md` 正文，并按还原后的目录层级放置。
5. 生成 Excel 清单，支持后续按目录层级统计文档数量和覆盖情况。
6. 输出机器可读的清单和运行报告，方便问题排查和后续知识库入库。


## 4. 用户与使用场景

### 4.1 主要用户

| 用户 | 诉求 |
| --- | --- |
| 工具开发者 | 获取稳定、可追溯、可导入知识库的 Markdown 语料 |
| LLM / Agent 系统维护者 | 将鸿蒙文档中心文档按目录结构导入 RAG、私有知识库或离线检索系统 |

### 4.2 核心场景

1. 一键从线上主索引获取全量 Markdown 文档。
2. 生成按目录层级放置的本地 Markdown 文件夹。
3. 生成 Excel 清单，用于按一级目录、二级目录、二级别名、三级目录等字段统计。
4. 生成运行报告，识别下载失败、重复 URL、标题冲突、异常层级等问题。
5. 每次运行替换上一轮输出，获得一份最新的完整文档快照。

## 5. 输入源

### 5.1 鸿蒙文档中心 llms

主索引地址：

```text
https://developer.huawei.com/config/llms.txt?72
```

主索引结构示例：

```markdown
# HarmonyOS Developer Documentation
update_time: YYYY-MM-DD 00:00:00

## Docs

### Development and Testing

- [Getting Started](https://developer.huawei.com/consumer/cn/llms/docs-getting-started.txt): Getting Started provides ...
```

解析口径：

1. `###` 标题表示一级目录。
2. `- [标题](URL): 描述` 表示该一级目录下的二级目录。
3. 二级目录 URL 必须匹配 `docs-{alias}.txt`。
4. `alias` 从 URL 文件名提取，例如 `docs-ux-design.txt` -> `ux-design`。
5. 一级目录和二级目录顺序必须保留主索引中的原始顺序。

### 5.2 二级 llms

二级索引地址规则：

```text
https://developer.huawei.com/consumer/cn/llms/docs-{alias}.txt
```

二级索引结构示例：

```markdown
# API Reference
update_time: 2026-07-12T18:02:12.640472068Z

# Docs

- [设计指南-通用设计基础-设计理念](https://developer.huawei.com/consumer/cn/doc/design-guides/design-concepts-0000001795698445.md):设计理念
```

解析口径：

1. 不使用顶部 `# API Reference` 作为目录标题。
2. 只解析 `# Docs` 后面的 Markdown 列表项。
3. 每个列表项表示一篇 Markdown 文档。
4. 链接标题是目录还原的核心依据。
5. 链接 URL 是 Markdown 正文地址。
6. `:` 后面的文本作为摘要或短标题字段保留，不参与目录还原。

## 6. 目录还原规则

### 6.1 层级来源

| 层级 | 来源 |
| --- | --- |
| 一级目录 | 鸿蒙文档中心 `llms.txt` 中的 `###` 标题 |
| 二级目录名称 | 鸿蒙文档中心 `llms.txt` 中的二级链接标题，默认写入输出目录、Excel 和 `tree.json`；仅当开启“去掉二级目录”配置时才省略 |
| 二级别名 | 二级链接 URL 的 `docs-{alias}.txt` |
| 三级及以下目录 | 二级 llms 中每篇文档的链接标题，按半角 `-` 拆分 |
| 文档正文 | 二级 llms 中每篇文档的 `.md` URL |

目录还原的最佳实践口径：

1. 默认配置下，输出目录、Excel 目录列、`tree.json` 都保留主 llms 中的二级目录名称。
2. 开启 `--omit-level2-directory` 后，输出目录、Excel 目录列、`tree.json` 才省略主 llms 中的二级目录名称。
3. 二级 llms 文档标题拆分出的第一段属于真实内容层级，例如 `设计指南`、`FAQ`、`API参考`、`最佳实践`，无论是否去掉二级目录名称，都必须保留。
4. Excel 始终使用 `二级别名` 和 `二级llms地址` 追溯来源；默认配置下额外保留 `二级目录` 列。

### 6.2 标题拆分规则

对二级 llms 中的链接标题执行以下规则：

1. 使用半角连字符 `-` 拆分。
2. 拆分后每一段执行 trim。
3. 空段丢弃。
4. 不对中文、英文、数字、括号、`/`、`&`、空格等字符做额外拆分。
5. 拆分后的最后一段视为文档叶子标题。
6. 拆分后的前面所有段视为三级及以下目录。
7. 如果标题不包含 `-`，则该标题直接作为文档叶子标题挂在一级目录下。

示例：

```text
一级目录：Design
二级别名：ux-design
二级 llms 标题：设计指南-通用设计基础-设计理念
Markdown 地址：https://developer.huawei.com/consumer/cn/doc/design-guides/design-concepts-0000001795698445.md
```

还原结果：

默认配置：

```text
Design/
  Design/
    设计指南/
      通用设计基础/
        设计理念.md
```

开启 `--omit-level2-directory` 后：

```text
Design/
  设计指南/
    通用设计基础/
      设计理念.md
```

### 6.3 动态深度

目录深度不能写死。当前线上抽样统计中，二级 llms 标题拆分深度从 3 到 17 不等。系统应根据运行时实际最大深度动态生成目录层级和 Excel 列。

Excel 中建议按鸿蒙文档中心层级继续编号：

```text
一级目录
三级目录
四级目录
...
N级目录
```

其中 `三级目录` 对应二级 llms 标题拆分后的第 1 段。

### 6.4 文件命名规则

Markdown 文件名使用正文中的一级主标题，即 Markdown 内容里第一个 `# 主标题`。

文件名格式：

```text
{Markdown正文一级主标题}.md
```

处理规则：

1. 下载 Markdown 正文后，读取第一个以 `# ` 开头的一级标题。
2. 去掉开头的 `#` 和两侧空白，作为本地文件名。
3. 文件扩展名统一使用 `.md`。
4. 如果正文中没有一级标题，则回退使用二级 llms 标题拆分后的文档叶子标题。
5. 按现网目录结构划分后，文件名预期不会重复；如实际运行中出现冲突，应记录到运行报告中。
6. 如果运行模式为“只生成清单，不下载正文”，则 `md文件名` 可先使用文档叶子标题作为临时值，并在字段中标记为未从正文主标题解析。

示例：

```text
设计理念.md
```

### 6.5 路径安全规则

落盘路径需要做安全处理：

1. 保留中文、英文、数字、空格、括号等常见字符。
2. 替换文件系统不安全字符：`/`、`\`、`:`、`*`、`?`、`"`、`<`、`>`、`|`。
3. 连续空白压缩为单个空格。
4. 单段目录名过长时截断，并保留可识别前缀。
5. 同一路径冲突时追加短 hash 或序号。

## 7. 输出要求

### 7.1 输出目录

建议输出到固定目录：

```text
outputs/current/
```

每次运行前清空并替换该目录下的上一次输出，不做历史版本保留和历史差异对比。

目录结构：

```text
outputs/current/
  llms/
    docs-{alias}.txt
  markdown/
    {一级目录}/
      {二级目录}/
        {三级目录}/
          ...
            {Markdown正文一级主标题}.md
  manifest.xlsx
  manifest.jsonl
  tree.json
  run_report.json
  failures.jsonl
```

### 7.2 Excel 清单

文件名：

```text
manifest.xlsx
```

Excel 文件统一使用 `.xlsx` 格式，不使用旧版 `.xls`。

工作表：

| Sheet | 用途 |
| --- | --- |
| `文档清单` | 一篇 Markdown 一行，供统计和筛选 |
| `目录统计` | 按一级目录、二级别名、二级 llms 地址汇总文档数量 |
| `运行信息` | 本次运行的输入地址、更新时间、总数、失败数 |

### 7.3 `文档清单` 字段

固定字段：

| 字段 | 说明 |
| --- | --- |
| `序号` | 从 1 开始的行号 |
| `一级目录` | 鸿蒙文档中心 `llms.txt` 的 `###` 标题 |
| `二级目录` | 鸿蒙文档中心 `llms.txt` 中的二级链接标题；开启 `--omit-level2-directory` 时不输出该列 |
| `二级别名` | `docs-{alias}.txt` 中的 alias |
| `二级llms地址` | 二级 llms URL |
| `文档标题路径` | 二级 llms 中原始链接标题 |
| `md地址` | Markdown 正文 URL |
| `md文件名` | 使用 Markdown 正文第一个 `# 主标题` 生成的本地文件名 |
| `本地相对路径` | 相对 `outputs/current/markdown/` 的路径 |
| `文档叶子标题` | 标题拆分后的最后一段 |
| `标题拆分深度` | 二级 llms 标题按 `-` 拆分后的段数 |
| `摘要` | 二级 llms 中 `:` 后的文本 |
| `下载状态` | `success` / `failed` / `skipped` |
| `失败原因` | 下载失败时记录错误 |

动态目录字段：

```text
三级目录
四级目录
五级目录
...
N级目录
```

生成规则：

1. `N` 等于本次运行中最大标题拆分深度 + 2。
2. 如果某篇文档没有对应深度，则该列为空。
3. 动态目录字段必须位于 `摘要` 前，方便 Excel 筛选和透视。

### 7.4 `manifest.jsonl`

一行一个 JSON 对象，用于机器处理。建议字段与 Excel 主表保持一致，并额外保留：

```json
{
  "source_level1_order": 1,
  "source_level2_order": 1,
  "document_order_in_level2": 1,
  "title_parts": ["设计指南", "通用设计基础", "设计理念"],
  "fetched_at": "YYYY-MM-DDTHH:mm:ssZ"
}
```

### 7.5 `tree.json`

用于表达与本地 Markdown 输出一致的目录树。默认配置下，`tree.json` 插入主 llms 中的二级目录名称；开启 `--omit-level2-directory` 后，才只保留一级目录和二级 llms 标题拆分出来的内容层级。默认结构示例：

```json
{
  "name": "HarmonyOS Developer Documentation",
  "type": "root",
  "children": [
    {
      "name": "Design",
      "type": "level1",
      "children": [
        {
          "name": "Design",
          "type": "level2",
          "alias": "ux-design",
          "children": []
        }
      ]
    }
  ]
}
```

### 7.6 `run_report.json`

记录本次运行的统计和异常：

```json
{
  "root_llms_url": "https://developer.huawei.com/config/llms.txt?72",
  "level1_count": 8,
  "level2_count": 24,
  "document_count": 20412,
  "download_success_count": 20412,
  "download_failure_count": 0,
  "max_title_depth": 17,
  "duplicate_url_count": 0,
  "duplicate_output_path_count": 0
}
```

说明：`document_count` 等数值是运行结果，不应硬编码；上方数字仅为示例。

## 8. 功能需求

### 8.1 主索引获取

1. 支持从线上 URL 获取主 `llms.txt`。
2. 支持从本地文件读取主 `llms.txt`，便于测试和离线调试。
3. 支持记录主索引的 `update_time`。
4. 主索引下载失败时，任务应失败并输出明确错误。

### 8.2 二级索引获取

1. 从主索引中解析二级 llms URL。
2. 并发下载二级 llms，默认并发数可配置。
3. 保留每个二级 llms 的原始文本副本到 `outputs/current/llms/docs-{alias}.txt`。
4. 单个二级 llms 下载失败时不中断全局任务，但必须进入失败报告。

### 8.3 文档链接解析

1. 只解析 `# Docs` 后的列表项。
2. 只接受 Markdown 链接格式：`- [标题](URL):摘要`。
3. URL 必须以 `.md` 结尾。
4. 标题、URL、摘要都应原样保留。
5. 解析异常的行进入 `failures.jsonl`。

### 8.4 Markdown 正文下载

1. 支持下载所有 `.md` 地址。
2. 支持断点跳过：本地文件已存在且大小不为 0 时可跳过。
3. 支持重试，默认 3 次。
4. 支持失败继续，最终在报告中列出失败 URL。
5. 下载后的正文不做内容改写。

### 8.5 目录落盘

1. 按还原目录层级创建文件夹。
2. 文件名使用 Markdown 正文中的第一个 `# 主标题`。
3. 本地相对路径写入 Excel 和 JSONL。
4. 如果正文没有 `# 主标题`，回退使用二级 llms 标题拆分后的文档叶子标题。
5. 如果目录或文件名冲突，先记录冲突信息；是否追加短 hash 作为兜底策略由实现配置决定。

### 8.6 Excel 生成

1. 生成 `manifest.xlsx`。
2. `文档清单` 必须包含筛选行。
3. 冻结首行和前两列。
4. `md地址`、`二级llms地址` 保留为可复制的纯文本 URL。
5. 所有目录层级列都可筛选。
6. `目录统计` 按一级目录、二级别名、二级 llms 地址汇总文档数量。
7. `运行信息` 记录输入源、运行时间、总文档数、失败数和最大层级深度。

## 9. CLI 设计

建议命令：

```bash
python3 src/cli.py build \
  --root-url https://developer.huawei.com/config/llms.txt?72 \
  --output-dir outputs/current \
  --download-md \
  --xlsx
```

建议参数：

| 参数 | 说明 | 默认值 |
| --- | --- | --- |
| `--root-url` | 鸿蒙文档中心 llms URL | `https://developer.huawei.com/config/llms.txt?72` |
| `--root-file` | 本地主索引文件，优先级高于 URL | 空 |
| `--output-dir` | 输出目录 | `outputs/current` |
| `--download-md` | 是否下载 Markdown 正文 | 开启 |
| `--no-download-md` | 只生成清单，不下载正文 | 关闭 |
| `--concurrency` | 下载并发数 | `8` |
| `--retry` | 下载重试次数 | `3` |
| `--timeout` | 单请求超时时间 | `30s` |
| `--xlsx` | 是否生成 Excel 清单 | 开启 |
| `--jsonl` | 是否生成 JSONL 清单 | 开启 |
| `--omit-level2-directory` | 是否在输出目录、Excel 和 `tree.json` 中去掉主 llms 的二级目录名称 | 默认关闭 |

## 10. 数据质量校验

运行结束必须校验：

1. 主索引至少解析到 1 个一级目录。
2. 主索引至少解析到 1 个二级 llms。
3. 每个二级 llms 都有明确 alias。
4. 每条文档记录都有 `md地址`。
5. 所有 `md地址` 都以 `.md` 结尾。
6. `文档清单` 行数等于解析出的文档数。
7. `manifest.jsonl` 行数等于解析出的文档数。
8. `run_report.json.document_count` 等于 Excel 主表行数。
9. 下载成功数 + 下载失败数 + 跳过数等于文档总数。
10. 动态目录列数量等于最大标题拆分深度。

## 11. 验收标准

### 11.1 当前版本验收

1. 能从 `https://developer.huawei.com/config/llms.txt?72` 成功解析一级目录和二级 llms。
2. 能成功解析 24 个二级 llms 中的文档链接；数量以线上实时结果为准。
3. 能生成 `manifest.xlsx`，且包含 `md地址` 和所有目录层级列。
4. 能生成 `manifest.jsonl`、`tree.json`、`run_report.json`。
5. 能按目录层级下载并放置 Markdown 文件。
6. Excel 中任意一行可追溯到：
   - 鸿蒙文档中心一级目录
   - 二级 llms URL
   - 原始文档标题路径
   - Markdown 正文 URL
   - 本地相对路径

### 11.2 人工抽检样例

抽检文档：

```text
二级 llms：https://developer.huawei.com/consumer/cn/llms/docs-ux-design.txt
标题路径：设计指南-通用设计基础-设计理念
md地址：https://developer.huawei.com/consumer/cn/doc/design-guides/design-concepts-0000001795698445.md
```

预期 Excel 字段：

| 字段 | 预期值 |
| --- | --- |
| 一级目录 | `Design` |
| 二级目录 | `Design` |
| 二级别名 | `ux-design` |
| 三级目录 | `设计指南` |
| 四级目录 | `通用设计基础` |
| 五级目录 | `设计理念` |
| 文档叶子标题 | `设计理念` |
| md地址 | `https://developer.huawei.com/consumer/cn/doc/design-guides/design-concepts-0000001795698445.md` |

## 12. 风险与处理

| 风险 | 影响 | 处理 |
| --- | --- | --- |
| 线上 llms 格式变化 | 解析失败或漏数据 | 使用严格校验和失败报告；保留原始 llms 文本 |
| 标题中存在不表示目录的 `-` | 目录层级可能被误拆 | 当前版本按既有约定拆分；异常通过 Excel 人工筛查 |
| 同一目录下正文主标题重复 | 本地文件覆盖 | 按现网目录结构预期不会重复；若出现则记录冲突，必要时使用短 hash 兜底 |
| 路径过长 | 部分系统写入失败 | 单段截断，总路径长度超限时追加 hash |
| 下载失败 | 本地语料不完整 | 重试、失败继续、报告记录 |
| Excel 列过多 | 使用不便 | 动态生成到最大深度，同时保留 JSONL |

## 13. 后续迭代

1. 本地搜索索引：为 Markdown 目录生成全文检索索引。
2. 知识库导入包：输出适配 RAG / NotebookLM / 其他知识库的导入格式。
3. 目录异常检测：识别层级过深、孤立节点、重复标题、异常字符。

## 14. 已确认决策

1. 保留二级 llms 原始文本副本到输出目录。
2. 不做历史版本保留和历史差异对比；每次运行直接替换为最新输出。
