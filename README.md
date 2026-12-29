# easy-get_arxiv-paper

用命令行查 arXiv、在 Python 中处理论文记录，或给 AI Agent 提供检索、详情和导出工具。检索直连 arXiv，不需要模型密钥。AI 如何分析论文由调用方决定。

```bash
arxiv-search "RLVR" --category cs.CL --year 2025 --limit 10
arxiv-search --ids 1706.03762v1 1706.03762v2 --output versions.md
```

## 安装

需要 Python 3.11 或更高版本。在仓库根目录执行以下命令。推荐先创建并激活虚拟环境。

```bash
python -m venv .venv
# Windows PowerShell
.\.venv\Scripts\Activate.ps1
# macOS / Linux 请改用 source .venv/bin/activate
python -m pip install .
```

| 用途 | 安装命令 |
| --- | --- |
| CLI、Python API、JSON、Markdown | `python -m pip install .` |
| 加上 Word 和 Excel | `python -m pip install ".[office]"` |
| 加上 MCP | `python -m pip install ".[mcp]"` |
| 全部功能 | `python -m pip install ".[mcp,office]"` |

基础安装依赖 feedparser 和 filelock。只有导出 Office 文件才需要 python-docx 或 openpyxl。可用 `arxiv-search --help` 检查安装。若找不到命令，请激活安装时的环境，或运行 `python -m easy_arxiv.cli --help`。

## 命令行

```bash
# 按提交时间排序，默认在终端预览
arxiv-search "reinforcement learning" --sort newest --limit 20

# 带布尔分组的高级查询（Bash 或 PowerShell）
arxiv-search --raw '(ti:RLVR OR abs:"verifiable rewards") AND cat:cs.CL' --json

# 指定论文版本与输出顺序
arxiv-search --ids 1706.03762v2 1706.03762v1 --output versions.xlsx

# 根据文件后缀选择 .docx、.xlsx、.md 或 .json
arxiv-search "RLVR" --limit 30 --output papers.docx
```

| 参数 | 行为 |
| --- | --- |
| `query`、`--raw` | 普通多词查询按短语处理。高级模式接受原生 arXiv 表达式，不用手动 URL 编码 |
| `--category`、`--year` | 按分类和 UTC 提交年份限制。年份与会议举办时间可能不同 |
| `--sort` | relevance（默认）、newest、oldest、updated |
| `--start`、`--limit` | 上游起始位置从 0 计，默认扫描 10 条候选。两者之和不超过 30,000 |
| `--ids` | 按 ID 获取，不能与查询条件混用。省略版本号时获取最新版本，支持旧式 ID |
| `--json` | 标准输出为 UTF-8 JSON，包含完整记录。错误写入标准错误 |
| `--output` | 写入指定的新文件，父目录必须存在。文件已存在或指定版本有缺失时拒绝导出 |

搜索结果含 `schema_version`、`count`、`papers`、`upstream_total`、`next_start` 和 `warnings`。按 ID 查询会列出 `missing_ids`。无匹配是成功的空结果。退出码 2 表示参数错误，3 表示请求失败或导出所需的记录缺失，4 表示文件导出失败。JSON 错误含 `code`、`message`、`retryable`。

下一页使用原查询和返回的 `next_start`。去重和本地备注过滤会减少输出条数，不要将 `count` 直接当作翻页步长。分页期间上游数据可能变化，跨调用合并时应按版本 ID 去重。

## Python API

```python
from easy_arxiv import search, get_papers, export_papers

page = search("RLVR", category="cs.CL", year=2025, sort="newest", limit=10)
for paper in page.papers:
    print(paper.arxiv_id, paper.title, paper.abs_url)

# 使用已有记录离线导出
if page.papers:
    result = export_papers(page.papers[:3], format="md", path="selected.md")
    print(result.count, result.path)

versions = get_papers(["1706.03762v1", "1706.03762v2"])
print(versions.missing_ids)
```

`Paper` 包含版本 ID、标题、原顺序作者、提交和更新时间、摘要、摘要页和 PDF 链接、主分类、全部分类、作者备注及期刊信息。不会自动下载 PDF。可选字段缺失时返回 None。用 `page.to_dict(brief=True)` 获取适合展示的短列表。

参数错误抛出 `ValueError`，上游异常抛出 `ArxivError`，写入失败抛出其子类 `ExportError`。

## 给 AI Agent 使用

### Skill

将 [skills/easy-arxiv](skills/easy-arxiv/SKILL.md) 整个目录放入客户端支持的技能目录。例如 Codex 用户可以复制到 `~/.codex/skills/easy-arxiv/`。确保客户端能找到已安装的 `arxiv-search` 或已配置下方的 MCP 服务。Skill 说明如何构造查询、筛选候选、按版本取摘要和按需导出。

### 本地 MCP

安装 mcp 可选依赖后，让客户端通过 stdio 启动 `arxiv-mcp`。以下为支持 `mcpServers` 的客户端示例。若客户端没有继承终端 PATH，将 command 换成虚拟环境中可执行文件的绝对路径。

```json
{
  "mcpServers": {
    "easy-arxiv": {
      "command": "arxiv-mcp",
      "args": []
    }
  }
}
```

默认只有两个读取工具。若需授权写入，请先创建专用目录，再把 args 改为 `["--export-dir", "D:/Papers"]` 或对应系统的绝对路径并重启。只有启动配置能指定目录。服务器没有对外监听端口。

| 工具 | 使用方式 |
| --- | --- |
| `search_papers` | 传 query，可选 category、year、sort、start、limit、raw。每页默认 10 条，最多 50 条。简表最多展示前三位作者 |
| `get_papers` | 传 1–10 个 ids，取完整摘要和元数据。检查 missing_ids |
| `export_papers` | 启用后传 1–100 个 ids、format（md、docx、xlsx）和 filename（不含扩展名）。返回路径、格式和实际条数 |

可试着请求 “检索 2025 年 cs.CL 的 10 篇 RLVR 论文，按标题选出 3 篇，读摘要后列出原文链接”。启用导出后可追加 “把这 3 篇按上述顺序保存为 Excel”。

导出文件名允许 1–100 个字母、汉字、数字、下划线、连字符和内部空格。禁止路径和覆盖，缺失版本时不生成不完整文件。MCP 进程按版本 ID 最多缓存 200 条记录，15 分钟内可复用。进程退出后重新获取。裸 ID 需查询当前最新版本。

## 从旧脚本迁移

安装 office 依赖后，`python get_paper.py` 仍读取文件顶部的示例条件，在 `output/` 生成 Word 和 Excel，遇到重名自动编号。传入参数时转交新 CLI。导入模块不会触发请求或创建文件。

- 主题条件与备注备选组用 AND 连接，组内用 OR。旧示例最多扫描 2,000 条候选，结果数量可能与旧版不同。
- `co:` 指作者备注。示例本地过滤将 ACL 和 NAACL 分开匹配，缺少备注的记录在启用过滤时可能被排除。备注无法证明会议录用情况。
- Excel 保留 12 列，末位作者取作者列表最后一人。主分类优先使用 arXiv 指定值。原脚本的 `need_res` 列定制可迁移到 Python API，自行选择字段。
- 文件名中的 2023 不参与搜索。请使用 `--year 2023` 或原生 `submittedDate` 条件。

## 请求限制与开发

每次最多请求 200 条搜索结果，按 ID 补查每批最多 50 条。依据 [arXiv API 使用条款](https://info.arxiv.org/help/api/tou.html#rate-limits)，同一用户的本地进程共用缓存目录中的锁和时间戳，串行请求，起始时间至少相隔 3 秒。跨设备或不同系统账号请自行统一调度。首次查询需能写入用户缓存目录。临时错误最多额外重试两次，遵循 Retry-After。参见 [arXiv API 手册](https://info.arxiv.org/help/api/user-manual.html)。

```bash
python -m pip install -e ".[dev,mcp,office]"
python -m pytest -q
ruff check .
ruff format --check .
python -m build --wheel
```

测试使用本地 Atom 样例，覆盖检索、格式导出和真实 stdio 子进程。GitHub Actions 在 Windows 和 Linux 上检查 Python 3.11、3.14。许可证见 [Apache-2.0](LICENSE)。
