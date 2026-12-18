# 统一 CLI 协议与批量编辑规范

本参考文档说明 `scripts/docx_tool.py` 的全局选项、JSON 响应信封、`inspect` 分页协议、`edit` 批量操作清单与 `merge-runs` 预处理工具。

## 1. 统一命令形式与全局选项

```bash
python3 scripts/docx_tool.py [--metrics-log <path.jsonl>] [--report-dir <dir>] <command> [args...]
```

- `--version`：输出当前 CLI 版本号。
- `--metrics-log <path.jsonl>`：也可通过环境变量 `DOCX_METRICS_LOG` 指定，以 JSONL 格式记录每次调用的命令名、耗时、输出字符数、截断状态与退出码。
- `--report-dir <dir>`：也可通过环境变量 `DOCX_REPORT_DIR` 指定，用于设置超限完整 JSON 报告与错误诊断的落盘目录。未显式指定时，若输入或输出位于 `outputs/` 下则写入同级 `reports/`，否则写入当前工作目录的 `.docx_reports/`。

### 统一输入输出约定

- 所有文档子命令均支持位置参数 `input` 与 `-o/--output`。
- 支持 `--spec` 的子命令包括 `edit`、`style set`、`image`、`table`、`cross-ref` 和 `formula`，均可在 JSON 中提供 `input` 与 `output`，也可通过位置参数 `input`、`-i/--input` 或 `-o/--output` 覆盖。

### JSON 响应信封

所有子命令返回单行紧凑 JSON，stdout 严格控制在 4,000 字符以内：

```json
{
  "ok": true,
  "action": "edit",
  "summary": "Executed 3 batch operation(s) (3 target(s) updated).",
  "affected_ids": ["tbl_0_r4_c1", "tbl_1_r1_c0"],
  "warnings": [],
  "output_path": "/abs/path/to/out.docx"
}
```

当响应超出 4,000 字符或发生结构化错误时，完整载荷写入工作区报告目录并在 stdout 中返回 `report_path`。出错时 `ok` 为 `false`，包含 `error_code`、`message` 以及可选的 `hint` 和 `report_path`。

## 2. `inspect` 选项参考

```bash
python3 scripts/docx_tool.py inspect <input.docx> [options]
```

| 参数 | 默认值 | 说明 |
| :--- | :--- | :--- |
| `--targets` | `outline,styles,tables` | 逗号分隔目标，可选 `outline`、`styles`、`paragraphs`、`tables`、`sections`、`cross-page-tables`。长文档建议每次查询单一目标 |
| `--section <text>` | 无 | 将 `paragraphs` 限定在首个包含 `<text>` 的标题所属章节内 |
| `--query <text>` | 无 | 跨正文段落与表格单元格搜索关键词，返回命中位置与上下文片段 |
| `--offset <int>` | `0` | `paragraphs`、`tables`、`styles`、`outline` 的分页偏移量，不支持 `--start` 或 `--range` |
| `--limit <int>` | `20` | 每个目标最多返回的条目数；超出 4,000 字符预算时自动缩批并返回 `next_offset` 与 `budget_capped: true`，不落盘 |
| `--include-empty` | `false` | 在 `paragraphs` 结果中包含空段落 |
| `--all-styles` | `false` | 在 `styles` 结果中包含未使用的段落样式；默认仅显示核心样式及已使用样式 |
| `--detail` | `false` | 仅对 `cross-page-tables` 生效，即使未检出未拆分跨页表也输出全表逐项报告 |

## 3. `edit` 批量编辑清单规范

通过 `--spec <file.json>` 或 `--spec -` 从文件或标准输入传入：

```json
{
  "input": "/path/to/in.docx",
  "output": "/path/to/out.docx",
  "operations": [
    {"op": "set_cell_text", "table_index": 0, "row": 4, "col": 1, "text": "毕业设计题目"},
    {"op": "replace_paragraph", "target": {"contains": "待替换锚点"}, "text": "替换后的正文"}
  ]
}
```

### 支持的 `op` 操作类型

| `op` | 必填字段 | 行为与样式继承规则 |
| :--- | :--- | :--- |
| `replace_paragraph` | `target` 与 `text`，其中 `target` 支持 `index`、`heading` 或 `contains` | 保留目标段落 `<w:pPr>` 并继承首个有效 Run 的 `<w:rPr>` |
| `insert_after` | `target`、`paragraphs`，条目可为字符串或 `{text, style?}` 对象 | 在目标段落后插入；未显式指定 `style` 时克隆目标 `<w:pPr>` 与 `<w:rPr>`，同时去除分页和分节符 |
| `insert_before` | `target`、`paragraphs` | 同 `insert_after`，插入在目标段落之前 |
| `append_paragraph` | `paragraphs` 或 `text` | 追加至正文 `<w:sectPr>` 之前；未指定 `style` 时继承末尾段落格式 |
| `delete_paragraph` | `target` | 删除匹配到的段落节点 |
| `delete_range` | `target: {"start_index": N, "end_index": M}` | 删除闭区间 `[start_index, end_index]` 内的段落 |
| `set_cell_text` | `table_index`、`row`、`col`，以及 `text` 或 `paragraphs` | 替换单元格内容，并将该单元格首段的 `<w:pPr>` 与 `<w:rPr>` 继承到所有写入段落 |
| `replace_text` | `find`、`replace`；可选 `scope`，支持 `body`、`tables` 或 `all` | 原地替换匹配子串，保留原段落与字符样式 |

## 4. `merge-runs` 碎片 Run 合并

旧文档经过多人多次编辑或修订后，单个词句常被 `<w:r>` 节点切碎，导致文本检索漏匹配。执行 `merge-runs` 可合并相邻同格式 `<w:r>` 节点、清除 `rsid` 属性与 `proofErr` 标记，同时完整保留 `<w:ins>` 与 `<w:del>` 修订边界，不跨修订合并：

```bash
python3 scripts/docx_tool.py merge-runs input.docx -o merged.docx
# 省略 -o 时原地覆写输入文件
python3 scripts/docx_tool.py merge-runs input.docx
```
