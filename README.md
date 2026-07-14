# doccenter-llms

从华为开发者鸿蒙文档中心 `llms.txt` 获取全量二级 llms 和 Markdown 文档，并按目录层级落盘，同时生成 Excel 清单。

需求文档：[docs/prd.md](docs/prd.md)

主索引地址：

```text
https://developer.huawei.com/config/llms.txt?72
```

## 功能

- 读取鸿蒙文档中心 `llms.txt`，解析一级目录和二级目录。
- 下载 24 个二级 `docs-{alias}.txt`，并保存原始文本副本。
- 从二级 llms 中解析全部 `.md` 文档地址。
- 默认按“一级目录 / 二级目录 / 三级及以下目录”还原本地目录。
- 可通过 `--omit-level2-directory` 去掉主 llms 中的二级目录名称，仅保留“一级目录 / 三级及以下目录”。
- 下载 Markdown 正文，并使用正文里的第一个 `# 主标题` 作为文件名。
- 生成 `manifest.xlsx`，包含 `md地址`、二级目录、二级别名、二级 llms 地址、各级目录字段和下载状态。
- 每次运行替换 `outputs/current/`，不保留历史版本。

## 环境准备

项目依赖 Python 和 `openpyxl`。

检查依赖：

```bash
python3 - <<'PY'
import openpyxl
print(openpyxl.__version__)
PY
```

如果提示没有 `openpyxl`，安装依赖：

```bash
python3 -m pip install -r requirements.txt
```

## 运行方式

进入项目目录：

```bash
cd doccenter-llms
```

### 模拟验证：每个二级目录最多下载 100 篇

建议先跑这个模式验证链路。默认会保留二级目录：

```bash
python3 src/cli.py build \
  --output-dir outputs/current \
  --limit-per-level2 100 \
  --concurrency 16 \
  --retry 3 \
  --timeout 30
```

本模式会从每个二级目录最多取 100 篇 Markdown。二级目录本身不足 100 篇时，会下载该目录全部文档。

如果需要去掉主 llms 中的二级目录名称，加上：

```bash
python3 src/cli.py build \
  --output-dir outputs/current \
  --limit-per-level2 100 \
  --omit-level2-directory \
  --concurrency 16 \
  --retry 3 \
  --timeout 30
```

### 全量下载

确认验证模式正常后，去掉 `--limit-per-level2` 即可全量下载：

```bash
python3 src/cli.py build \
  --output-dir outputs/current \
  --concurrency 16 \
  --retry 3 \
  --timeout 30
```

### 只生成清单，不下载 Markdown 正文

用于快速检查主索引和二级索引解析：

```bash
python3 src/cli.py build \
  --output-dir outputs/current \
  --no-download-md
```

## 输出目录

所有输出都在：

```text
outputs/current/
```

每次运行前会清空并替换该目录。

输出文件：

```text
outputs/current/
  llms/
    root_llms.txt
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

## Excel 清单

Excel 文件：

```text
outputs/current/manifest.xlsx
```

工作表：

- `文档清单`：一篇 Markdown 一行，可按目录层级筛选和统计。
- `二级目录统计`：按一级目录、二级目录、二级别名、二级 llms 地址汇总文档数量。
- `运行信息`：记录本次运行的输入、文档数量、失败数和最大目录深度。

`文档清单` 主要字段：

- `一级目录`
- `二级目录`
- `二级别名`
- `二级llms地址`
- `文档标题路径`
- `md地址`
- `md文件名`
- `本地相对路径`
- `文档叶子标题`
- `标题拆分深度`
- `三级目录`、`四级目录`、`五级目录` ... 动态目录列
- `摘要`
- `下载状态`
- `失败原因`

## 常用参数

| 参数 | 说明 |
| --- | --- |
| `--root-url` | 鸿蒙文档中心 llms 地址，默认 `https://developer.huawei.com/config/llms.txt?72` |
| `--root-file` | 使用本地主索引文件，优先级高于 `--root-url` |
| `--output-dir` | 输出目录，默认建议使用 `outputs/current` |
| `--limit-per-level2 100` | 每个二级目录最多处理 100 篇，用于验证 |
| `--omit-level2-directory` | 去掉主 llms 中的二级目录名称；默认不启用 |
| `--no-download-md` | 不下载 Markdown 正文，只生成清单 |
| `--concurrency 16` | 并发下载数量 |
| `--retry 3` | 单个 URL 失败后的重试次数 |
| `--timeout 30` | 单个请求超时时间，单位秒 |

## 查看运行结果

运行过程中会输出阶段日志和下载进度，例如：

```text
[10:30:01] 开始获取主索引 llms.txt
[10:30:03] 二级 llms 下载进度: 5/24 (20.8%)
[10:30:12] Markdown 下载进度: 100/1826 (5.5%)
[10:31:20] 总结：文档 1826 篇；下载成功 1826；下载失败 0；跳过 0；失败记录 0；最大目录深度 11。
```

运行结束后先看报告：

```bash
cat outputs/current/run_report.json
```

检查失败项：

```bash
cat outputs/current/failures.jsonl
```

如果 `failures.jsonl` 为空，表示没有解析或下载失败。

统计已下载 Markdown 数量：

```bash
find outputs/current/markdown -type f -name '*.md' | wc -l
```

统计二级 llms 原始文本副本数量：

```bash
find outputs/current/llms -type f -name 'docs-*.txt' | wc -l
```

## 当前验证结果

最近一次模拟验证命令：

```bash
python3 src/cli.py build \
  --output-dir outputs/current \
  --limit-per-level2 100 \
  --concurrency 16 \
  --retry 3 \
  --timeout 30
```

验证结果：

- 一级目录：8 个
- 二级目录：24 个
- Markdown 文档：1,826 篇
- 下载失败：0
- 解析失败：0
- 最大标题拆分深度：11
- 二级 llms 原文副本：24 个

## Windows 便携包

可以生成一个 Windows 可直接使用的目录包，里面包含：

- Windows embeddable Python
- `openpyxl` 等依赖
- `src/cli.py`
- `run.cmd`

在 macOS / Linux 上执行：

```bash
python3 tools/build_windows_portable.py
```

生成目录：

```text
dist/doccenter-llms-windows/
```

把这个目录复制到 Windows 后，双击：

```text
run.cmd
```

默认会执行全量下载：

```cmd
python\python.exe src\cli.py build --output-dir outputs\current --concurrency 16 --retry 3 --timeout 30
```

也可以在 Windows 命令行里传参数，例如每个二级目录只下载 100 篇：

```cmd
run.cmd build --output-dir outputs\current --limit-per-level2 100 --concurrency 16 --retry 3 --timeout 30
```
